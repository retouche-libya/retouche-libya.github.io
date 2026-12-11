/**
 * Retouche store tracker — Google Apps Script web app.
 * Stores visits, carts, checkout leads, orders, customers and discount codes in this Google Sheet,
 * validates discount codes for the site, and returns statistics to the site's admin panel.
 *
 * 1) Change ADMIN_KEY below to a long secret only you know.
 * 2) Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 * 3) Paste the web app URL into the site's admin settings.
 */
const ADMIN_KEY = 'CHANGE-ME-to-a-long-secret';

const SHEETS = {
  Visits:    ['time', 'sid', 'page', 'referrer', 'device'],
  Carts:     ['sid', 'updated', 'items', 'total', 'name', 'phone', 'city', 'status', 'ts'],
  Orders:    ['time', 'orderNo', 'sid', 'name', 'phone', 'city', 'area', 'address', 'items', 'subtotal', 'delivery', 'total', 'note', 'status', 'coupon', 'discount'],
  Customers: ['phone', 'name', 'city', 'firstSeen', 'lastSeen', 'orders', 'spent', 'type', 'optin'],
  Coupons:   ['code', 'type', 'value', 'minOrder', 'expires', 'maxUses', 'uses', 'active', 'products', 'note']
};
const ABANDON_MINUTES = 30;
const TZ = 'Africa/Tripoli';

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const head = SHEETS[name];
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
  } else if (sh.getLastColumn() < head.length) {
    // Sheet made by an older version of this script: add the new column titles.
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  }
  return sh;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max || 500);
}

function phone_(p) {
  let d = String(p || '').replace(/\D/g, '');
  if (d.startsWith('00')) d = d.slice(2);
  if (d.startsWith('218')) d = d.slice(3);
  if (d.startsWith('0')) d = d.slice(1);
  return /^9[1-5]\d{7}$/.test(d) ? '0' + d : '';
}

// Stored with a leading apostrophe so Sheets keeps the 0 (the cell value reads back as "09...").
function tel_(p) {
  const t = phone_(p);
  return t ? "'" + t : '';
}

function itemsText_(items) {
  return (items || []).slice(0, 30).map(i => clean_(i.name, 80) + ' x' + Number(i.qty || 0)).join(' | ');
}

function findRow_(sh, col, value) {
  if (!value) return -1;
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const vals = sh.getRange(2, col, last - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).toUpperCase() === String(value).toUpperCase()) return i + 2;
  return -1;
}

function upsertCustomer_(d, isOrder, amount) {
  const phone = phone_(d.phone);
  if (!phone) return;
  const sh = sheet_('Customers');
  const n = SHEETS.Customers.length;
  const now = new Date();
  const optin = d.optin === true ? 'yes' : d.optin === false ? 'no' : '';
  const r = findRow_(sh, 1, phone);
  if (r < 0) {
    sh.appendRow(["'" + phone, clean_(d.name, 80), clean_(d.city, 60), now, now, isOrder ? 1 : 0, isOrder ? amount : 0, isOrder ? 'customer' : 'lead', optin || 'no']);
  } else {
    const row = sh.getRange(r, 1, 1, n).getValues()[0];
    row[0] = "'" + phone;
    row[1] = clean_(d.name, 80) || row[1];
    row[2] = clean_(d.city, 60) || row[2];
    row[4] = now;
    if (isOrder) { row[5] = Number(row[5] || 0) + 1; row[6] = Number(row[6] || 0) + amount; row[7] = 'customer'; }
    if (optin) row[8] = optin; else if (!row[8]) row[8] = 'no';
    sh.getRange(r, 1, 1, n).setValues([row]);
  }
}

function upsertCart_(d, status) {
  const sh = sheet_('Carts');
  const r = findRow_(sh, 1, d.sid);
  const prev = r > 0 ? sh.getRange(r, 1, 1, 9).getValues()[0] : null;
  // Requests can arrive out of order: ignore an event older than the one already stored.
  const ts = Number(d.ts) || Date.now();
  if (prev && Number(prev[8] || 0) > ts) return;
  // After an order, only a new non-empty cart reopens the row.
  if (prev && prev[7] === 'ordered' && status !== 'ordered' && !(status === 'open' && d.items && d.items.length)) return;
  const row = [
    clean_(d.sid, 40), new Date(),
    d.items ? itemsText_(d.items) : (prev ? prev[2] : ''),
    d.total != null ? Number(d.total) : (prev ? prev[3] : 0),
    clean_(d.name, 80) || (prev ? prev[4] : ''),
    tel_(d.phone) || (prev && prev[5] ? "'" + prev[5] : ''),
    clean_(d.city, 60) || (prev ? prev[6] : ''),
    status,
    ts
  ];
  if (r > 0) sh.getRange(r, 1, 1, 9).setValues([row]); else sh.appendRow(row);
}

/* ---------------- Discount codes ---------------- */

function dateStr_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

function couponFromRow_(c) {
  return {
    code: String(c[0]).toUpperCase(), type: c[1] === 'fixed' ? 'fixed' : 'percent', value: Number(c[2] || 0),
    minOrder: Number(c[3] || 0), expires: dateStr_(c[4]), maxUses: Number(c[5] || 0), uses: Number(c[6] || 0),
    active: c[7] !== 'no', products: String(c[8] || '').split(',').map(s => s.trim()).filter(String), note: String(c[9] || '')
  };
}

function coupons_() {
  return rows_('Coupons').filter(c => c[0]).map(couponFromRow_);
}

// Discount for a list of {id, price, qty}; codes limited to some products only discount those.
function discountFor_(cp, items) {
  const eligible = (items || []).filter(i => !cp.products.length || cp.products.indexOf(String(i.id)) >= 0)
                                .reduce((s, i) => s + Number(i.price || 0) * Number(i.qty || 0), 0);
  if (eligible <= 0) return 0;
  return Math.round(cp.type === 'fixed' ? Math.min(cp.value, eligible) : eligible * Math.min(cp.value, 100) / 100);
}

function checkCoupon_(code, items) {
  code = String(code || '').trim().toUpperCase();
  if (!code) return { ok: false, error: 'not-found' };
  const cp = coupons_().filter(c => c.code === code)[0];
  if (!cp || !cp.active) return { ok: false, error: 'not-found' };
  if (cp.expires && cp.expires < Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')) return { ok: false, error: 'expired' };
  if (cp.maxUses > 0 && cp.uses >= cp.maxUses) return { ok: false, error: 'used-up' };
  const subtotal = (items || []).reduce((s, i) => s + Number(i.price || 0) * Number(i.qty || 0), 0);
  if (cp.minOrder > 0 && subtotal < cp.minOrder) return { ok: false, error: 'min-order', minOrder: cp.minOrder };
  const discount = discountFor_(cp, items);
  if (discount <= 0) return { ok: false, error: 'not-applicable' };
  return { ok: true, code: cp.code, type: cp.type, value: cp.value, minOrder: cp.minOrder, products: cp.products, discount: discount };
}

function saveCoupon_(c) {
  const code = String(c.code || '').trim().toUpperCase();
  if (!/^[A-Z0-9_-]{3,20}$/.test(code)) return { ok: false, error: 'bad-code' };
  const sh = sheet_('Coupons');
  const r = findRow_(sh, 1, code);
  const uses = r > 0 ? Number(sh.getRange(r, 7).getValue() || 0) : 0;
  const row = [code, c.type === 'fixed' ? 'fixed' : 'percent', Math.max(0, Number(c.value || 0)), Math.max(0, Number(c.minOrder || 0)),
               c.expires ? "'" + String(c.expires).slice(0, 10) : '', Math.max(0, Number(c.maxUses || 0)), uses,
               c.active === false ? 'no' : 'yes', (c.products || []).map(String).join(','), clean_(c.note, 200)];
  if (r > 0) sh.getRange(r, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  return { ok: true };
}

function deleteCoupon_(code) {
  const sh = sheet_('Coupons');
  const r = findRow_(sh, 1, String(code || '').toUpperCase());
  if (r > 0) sh.deleteRow(r);
  return { ok: true };
}

/* ---------------- Web app ---------------- */

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  if (!d || !d.type) return json_({ ok: false });

  if (d.type === 'admin') {
    if (!keyOk_(d.key)) return json_({ ok: false, error: 'bad-key' });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (d.op === 'saveCoupon') return json_(saveCoupon_(d.coupon || {}));
      if (d.op === 'deleteCoupon') return json_(deleteCoupon_(d.code));
      return json_({ ok: false, error: 'bad-op' });
    } finally { lock.releaseLock(); }
  }

  if (!d.sid) return json_({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (d.type === 'visit') {
      sheet_('Visits').appendRow([new Date(), clean_(d.sid, 40), clean_(d.page, 120), clean_(d.ref, 200), clean_(d.device, 20)]);
    } else if (d.type === 'cart') {
      upsertCart_(d, d.items && d.items.length ? 'open' : 'empty');
    } else if (d.type === 'signup') {
      upsertCustomer_(d, false, 0);
    } else if (d.type === 'checkout') {
      upsertCart_(d, 'checkout');
      upsertCustomer_(d, false, 0);
    } else if (d.type === 'order') {
      const o = d.order || {};
      // The code is checked again here; the uses counter goes up only for a valid code.
      let coupon = '', discount = 0;
      if (o.coupon) {
        const c = checkCoupon_(o.coupon, o.items);
        if (c.ok) {
          coupon = c.code; discount = c.discount;
          const sh = sheet_('Coupons'), r = findRow_(sh, 1, c.code);
          if (r > 0) sh.getRange(r, 7).setValue(Number(sh.getRange(r, 7).getValue() || 0) + 1);
        } else {
          coupon = clean_(o.coupon, 20) + ' (غير صالح)';
        }
      }
      const total = Number(o.subtotal || 0) - discount + Number(o.delivery || 0);
      sheet_('Orders').appendRow([new Date(), clean_(o.no, 20), clean_(d.sid, 40), clean_(o.name, 80), tel_(o.phone),
        clean_(o.city, 60), clean_(o.area, 80), clean_(o.address, 200), itemsText_(o.items), Number(o.subtotal || 0),
        clean_(o.deliveryText, 60), clean_(o.totalText, 60), clean_(o.note, 300), 'جديد', coupon, discount]);
      upsertCart_({ sid: d.sid, ts: d.ts, items: o.items, total: o.subtotal, name: o.name, phone: o.phone, city: o.city }, 'ordered');
      upsertCustomer_(o, true, total);
    }
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function keyOk_(k) {
  return !!k && k === ADMIN_KEY && ADMIN_KEY.indexOf('CHANGE-ME') !== 0;
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'coupon') {
    let items = [];
    try { items = JSON.parse(p.items || '[]'); } catch (err) {}
    return json_(checkCoupon_(p.code, items));
  }
  if (p.action !== 'stats') return json_({ ok: true, service: 'retouche-tracker' });
  if (!keyOk_(p.key)) return json_({ ok: false, error: 'bad-key' });
  return json_(stats_());
}

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, SHEETS[name].length).getValues();
}

function dayKey_(d) {
  return Utilities.formatDate(new Date(d), TZ, 'yyyy-MM-dd');
}

function stats_() {
  const now = new Date();
  const visits = rows_('Visits'), carts = rows_('Carts'), orders = rows_('Orders'), customers = rows_('Customers');
  const today = dayKey_(now);
  const days = [];
  for (let i = 13; i >= 0; i--) days.push(dayKey_(new Date(now.getTime() - i * 864e5)));
  const perDay = {}; days.forEach(k => perDay[k] = 0);
  const uniq = {}, weekAgo = now.getTime() - 7 * 864e5;
  let v7 = 0, vToday = 0;
  visits.forEach(v => {
    const k = dayKey_(v[0]);
    if (k in perDay) perDay[k]++;
    if (k === today) vToday++;
    if (new Date(v[0]).getTime() >= weekAgo) v7++;
    uniq[v[1]] = 1;
  });
  const cutoff = now.getTime() - ABANDON_MINUTES * 60000;
  const abandoned = carts.filter(c => (c[7] === 'open' || c[7] === 'checkout') && new Date(c[1]).getTime() < cutoff && c[2]);
  const ordersToday = orders.filter(o => dayKey_(o[0]) === today).length;
  const sales = orders.reduce((s, o) => s + Number(o[9] || 0) - Number(o[15] || 0), 0);
  const iso = d => (d instanceof Date ? d.toISOString() : String(d));
  return {
    ok: true,
    generated: now.toISOString(),
    visits: { total: visits.length, today: vToday, last7: v7, unique: Object.keys(uniq).length,
              daily: days.map(k => ({ day: k, count: perDay[k] })) },
    orders: { total: orders.length, today: ordersToday, sales: sales },
    carts: { abandoned: abandoned.length, withPhone: abandoned.filter(c => c[5]).length },
    abandoned: abandoned.slice(-100).reverse().map(c => ({ updated: iso(c[1]), items: c[2], total: c[3], name: c[4], phone: c[5], city: c[6], stage: c[7] })),
    recentOrders: orders.slice(-50).reverse().map(o => ({ time: iso(o[0]), no: o[1], name: o[3], phone: o[4], city: o[5], area: o[6], items: o[8], subtotal: o[9], delivery: o[10], total: o[11], coupon: o[14], discount: o[15] })),
    customers: customers.map(c => ({ phone: c[0], name: c[1], city: c[2], firstSeen: iso(c[3]), lastSeen: iso(c[4]), orders: c[5], spent: c[6], type: c[7], optin: c[8] === 'yes' }))
                        .sort((a, b) => b.lastSeen.localeCompare(a.lastSeen)),
    coupons: coupons_()
  };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
