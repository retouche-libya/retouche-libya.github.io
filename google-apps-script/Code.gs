/**
 * Retouche store tracker — Google Apps Script web app.
 * Stores visits, carts, checkout leads, orders and customers in this Google Sheet,
 * and returns statistics to the site's admin panel.
 *
 * 1) Change ADMIN_KEY below to a long secret only you know.
 * 2) Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 * 3) Paste the web app URL into the site's admin settings.
 */
const ADMIN_KEY = 'CHANGE-ME-to-a-long-secret';

const SHEETS = {
  Visits:    ['time', 'sid', 'page', 'referrer', 'device'],
  Carts:     ['sid', 'updated', 'items', 'total', 'name', 'phone', 'city', 'status', 'ts'],
  Orders:    ['time', 'orderNo', 'sid', 'name', 'phone', 'city', 'area', 'address', 'items', 'subtotal', 'delivery', 'total', 'note', 'status'],
  Customers: ['phone', 'name', 'city', 'firstSeen', 'lastSeen', 'orders', 'spent', 'type']
};
const ABANDON_MINUTES = 30;

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold');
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
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]) === String(value)) return i + 2;
  return -1;
}

function upsertCustomer_(d, isOrder, amount) {
  const phone = phone_(d.phone);
  if (!phone) return;
  const sh = sheet_('Customers');
  const now = new Date();
  const r = findRow_(sh, 1, phone);
  if (r < 0) {
    sh.appendRow(["'" + phone, clean_(d.name, 80), clean_(d.city, 60), now, now, isOrder ? 1 : 0, isOrder ? amount : 0, isOrder ? 'customer' : 'lead']);
  } else {
    const row = sh.getRange(r, 1, 1, 8).getValues()[0];
    row[0] = "'" + phone;
    row[1] = clean_(d.name, 80) || row[1];
    row[2] = clean_(d.city, 60) || row[2];
    row[4] = now;
    if (isOrder) { row[5] = Number(row[5] || 0) + 1; row[6] = Number(row[6] || 0) + amount; row[7] = 'customer'; }
    sh.getRange(r, 1, 1, 8).setValues([row]);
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

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false }); }
  if (!d || !d.type || !d.sid) return json_({ ok: false });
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
      const total = Number(o.subtotal || 0) + Number(o.delivery || 0);
      sheet_('Orders').appendRow([new Date(), clean_(o.no, 20), clean_(d.sid, 40), clean_(o.name, 80), tel_(o.phone),
        clean_(o.city, 60), clean_(o.area, 80), clean_(o.address, 200), itemsText_(o.items), Number(o.subtotal || 0),
        clean_(o.deliveryText, 60), clean_(o.totalText, 60), clean_(o.note, 300), 'جديد']);
      upsertCart_({ sid: d.sid, ts: d.ts, items: o.items, total: o.subtotal, name: o.name, phone: o.phone, city: o.city }, 'ordered');
      upsertCustomer_(o, true, total);
    }
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action !== 'stats') return json_({ ok: true, service: 'retouche-tracker' });
  if (!p.key || p.key !== ADMIN_KEY || ADMIN_KEY.indexOf('CHANGE-ME') === 0) return json_({ ok: false, error: 'bad-key' });
  return json_(stats_());
}

function rows_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, SHEETS[name].length).getValues();
}

function dayKey_(d) {
  return Utilities.formatDate(new Date(d), 'Africa/Tripoli', 'yyyy-MM-dd');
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
  const sales = orders.reduce((s, o) => s + Number(o[9] || 0), 0);
  const iso = d => (d instanceof Date ? d.toISOString() : String(d));
  return {
    ok: true,
    generated: now.toISOString(),
    visits: { total: visits.length, today: vToday, last7: v7, unique: Object.keys(uniq).length,
              daily: days.map(k => ({ day: k, count: perDay[k] })) },
    orders: { total: orders.length, today: ordersToday, sales: sales },
    carts: { abandoned: abandoned.length, withPhone: abandoned.filter(c => c[5]).length },
    abandoned: abandoned.slice(-100).reverse().map(c => ({ updated: iso(c[1]), items: c[2], total: c[3], name: c[4], phone: c[5], city: c[6], stage: c[7] })),
    recentOrders: orders.slice(-50).reverse().map(o => ({ time: iso(o[0]), no: o[1], name: o[3], phone: o[4], city: o[5], area: o[6], items: o[8], subtotal: o[9], delivery: o[10], total: o[11] })),
    customers: customers.map(c => ({ phone: c[0], name: c[1], city: c[2], firstSeen: iso(c[3]), lastSeen: iso(c[4]), orders: c[5], spent: c[6], type: c[7] }))
                        .sort((a, b) => b.lastSeen.localeCompare(a.lastSeen))
  };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
