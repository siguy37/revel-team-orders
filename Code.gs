/**
 * Revel Kitchen Team Orders — backend (Google Apps Script)
 *
 * Stores every team order in a Google Sheet and emails admin@ (and the organizer)
 * when the organizer sends the order. Setup steps are in SETUP.md.
 */

// ===== SETTINGS =====
const ADMIN_EMAIL = 'admin@eatrevelkitchen.com';
const CC_EMAILS = 'simon@eatrevelkitchen.com,angelica@eatrevelkitchen.com';
const TAX_FOLDER_NAME = 'Team Order Tax Forms';   // created in your Drive on first upload
const SHEET_ID = '1I9VPpeC4_kr1AD81N4aiUEMSqn1FZfplJoKrQZVmFCE'; // the "Revel Team Orders" Google Sheet

// ===== entry point =====
function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    lock.waitLock(20000);
    out = handle_(req);
  } catch (err) {
    out = { error: String(err && err.message || err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('Revel team orders backend is running.');
}

// ===== sheets =====
function sheet_(name, headers) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < headers.length) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}
const ORD_H = ['id', 'key', 'status', 'team', 'organizer', 'phone', 'email', 'date', 'time', 'mode', 'address', 'location', 'deadline', 'taxExempt', 'notes', 'pay', 'finalNotes', 'taxFileUrl', 'createdAt', 'submittedAt', 'taxId'];
const ITEM_H = ['id', 'orderId', 'token', 'person', 'item', 'cat', 'details', 'notes', 'price', 'at'];
const orders_ = () => sheet_('Orders', ORD_H);
const items_ = () => sheet_('Items', ITEM_H);

function rows_(sh, headers) {
  const v = sh.getDataRange().getValues();
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; headers.forEach((h, j) => o[h] = r[j]); return o; });
}
function findOrder_(id) {
  return rows_(orders_(), ORD_H).find(o => String(o.id) === String(id));
}
function rid_(n) {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789'; let s = '';
  for (let i = 0; i < n; i++) s += a[Math.floor(Math.random() * a.length)];
  return s;
}
const clip_ = (s, n) => String(s == null ? '' : s).slice(0, n);
// Stored as plain text so Sheets never turns dates, times, phones or '=' into numbers or formulas
const txt_ = v => typeof v === 'string' && v !== '' ? "'" + v : v;
const PRIVATE_ = ['key', 'taxId', 'taxFileUrl'];
const publicOrder_ = o => { const c = {}; ORD_H.forEach(h => { if (PRIVATE_.indexOf(h) < 0) c[h] = o[h]; }); c.taxExempt = o.taxExempt === true || o.taxExempt === 'TRUE'; c.hasTaxDoc = !!o.taxFileUrl; return c; };
function saveTaxDoc_(team, f) {
  const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.type || 'application/pdf', clip_(team + ' tax form - ' + f.name, 120));
  return { blob: blob, url: taxFolder_().createFile(blob).getUrl() };
}

// ===== actions =====
function handle_(req) {
  const a = req.action;
  if (a === 'create') {
    const o = req.order || {};
    if (!o.team || !o.organizer || !o.email || !o.date || !o.time) throw new Error('Missing order details.');
    const id = rid_(7), key = rid_(10), now = new Date().toISOString();
    const rec = {
      id, key, status: 'open', team: clip_(o.team, 60), organizer: clip_(o.organizer, 60), phone: clip_(o.phone, 30),
      email: clip_(o.email, 80), date: clip_(o.date, 10), time: clip_(o.time, 5), mode: o.mode === 'Pickup' ? 'Pickup' : 'Delivery',
      address: clip_(o.address, 160), location: clip_(o.location, 20), deadline: clip_(o.deadline, 16), taxExempt: !!o.taxExempt,
      notes: clip_(o.notes, 500), pay: '', finalNotes: '', taxFileUrl: '', createdAt: now, submittedAt: '', taxId: o.taxExempt ? clip_(o.taxId, 40) : ''
    };
    if (o.taxExempt && req.taxFile && req.taxFile.data) rec.taxFileUrl = saveTaxDoc_(rec.team, req.taxFile).url;
    orders_().appendRow(ORD_H.map(h => txt_(rec[h])));
    return { order: publicOrder_(rec), key };
  }

  const o = findOrder_(req.id);
  if (!o) throw new Error("We couldn't find that order. Check the link.");

  if (a === 'get') {
    const items = rows_(items_(), ITEM_H).filter(i => String(i.orderId) === String(o.id))
      .map(i => ({ id: i.id, person: i.person, item: i.item, cat: i.cat, details: i.details, notes: i.notes, price: Number(i.price) || 0, at: i.at }));
    return { order: publicOrder_(o), items };
  }

  if (a === 'addItem') {
    if (o.status !== 'open') throw new Error('This order has already been sent to Revel.');
    const it = req.item || {};
    if (!it.person || !it.item) throw new Error('Add your name and a meal.');
    const id = rid_(9), token = rid_(10);
    const rec = { id, orderId: o.id, token, person: clip_(it.person, 40), item: clip_(it.item, 60), cat: clip_(it.cat, 30),
      details: clip_(it.details, 400), notes: clip_(it.notes, 140), price: Math.max(0, Math.min(100, Number(it.price) || 0)), at: new Date().toISOString() };
    items_().appendRow(ITEM_H.map(h => txt_(rec[h])));
    return { id, token };
  }

  if (a === 'removeItem') {
    if (o.status !== 'open') throw new Error('This order has already been sent.');
    const sh = items_();
    const it = rows_(sh, ITEM_H).find(i => String(i.id) === String(req.itemId) && String(i.orderId) === String(o.id));
    if (!it) throw new Error('That meal is already gone.');
    if (String(it.token) !== String(req.token) && String(o.key) !== String(req.key)) throw new Error('Only the person who added it, or the organizer, can remove it.');
    sh.deleteRow(it._row);
    return { ok: true };
  }

  if (a === 'submit') {
    if (String(o.key) !== String(req.key)) throw new Error('Only the organizer can send the order.');
    if (o.status !== 'open') throw new Error('This order was already sent.');
    let taxUrl = String(o.taxFileUrl || ''), taxBlob = null;
    if (req.taxFile && req.taxFile.data) { const t = saveTaxDoc_(o.team, req.taxFile); taxBlob = t.blob; taxUrl = t.url; }
    else if (taxUrl) { try { taxBlob = DriveApp.getFileById(taxUrl.match(/[-\w]{25,}/)[0]).getBlob(); } catch (x) {} }
    if (req.taxId && !o.taxId) { const sh0 = orders_(); sh0.getRange(o._row, ORD_H.indexOf('taxId') + 1).setValue(txt_(clip_(req.taxId, 40))); o.taxId = clip_(req.taxId, 40); }
    const now = new Date().toISOString();
    const sh = orders_();
    const set = (h, v) => sh.getRange(o._row, ORD_H.indexOf(h) + 1).setValue(v);
    set('status', 'submitted'); set('submittedAt', txt_(now)); set('pay', txt_(clip_(req.pay, 40))); set('finalNotes', txt_(clip_(req.notes, 500))); set('taxFileUrl', txt_(taxUrl));
    Object.assign(o, { status: 'submitted', submittedAt: now, pay: clip_(req.pay, 40), finalNotes: clip_(req.notes, 500), taxFileUrl: taxUrl });
    const items = rows_(items_(), ITEM_H).filter(i => String(i.orderId) === String(o.id));
    sendEmails_(o, items, taxBlob);
    return { order: publicOrder_(o), emailed: true };
  }

  throw new Error('Unknown action');
}

function taxFolder_() {
  const it = DriveApp.getFoldersByName(TAX_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(TAX_FOLDER_NAME);
}

// ===== email =====
function sendEmails_(o, items, taxBlob) {
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
  const money = n => '$' + (Number(n) || 0).toFixed(2);
  const sorted = items.slice().sort((a, b) => String(a.person).localeCompare(String(b.person)));
  const total = items.reduce((s, i) => s + (Number(i.price) || 0), 0);
  const counts = {}; items.forEach(i => counts[i.item] = (counts[i.item] || 0) + 1);
  const when = o.date + ' at ' + o.time;
  const where = o.mode === 'Delivery' ? 'Delivery to ' + o.address : 'Pickup at Revel ' + o.location;

  const rows = sorted.map(i => '<tr><td style="padding:6px;border-bottom:1px solid #ddd"><b>' + esc(i.person) + '</b></td><td style="padding:6px;border-bottom:1px solid #ddd">' + esc(i.item) +
    (i.details ? '<br><span style="color:#555;font-size:13px">' + esc(i.details) + '</span>' : '') +
    (i.notes ? '<br><span style="color:#c80f61;font-size:13px">Note: ' + esc(i.notes) + '</span>' : '') +
    '</td><td style="padding:6px;border-bottom:1px solid #ddd;text-align:right">' + money(i.price) + '</td></tr>').join('');
  const countRows = Object.keys(counts).sort((a, b) => counts[b] - counts[a]).map(k => '<li>' + counts[k] + ' × ' + esc(k) + '</li>').join('');

  const info = '<p><b>' + esc(o.team) + '</b><br>' + esc(when) + '<br>' + esc(where) + '<br>Revel location: ' + esc(o.location) +
    '<br>Organizer: ' + esc(o.organizer) + ' · ' + esc(o.phone) + ' · ' + esc(o.email) +
    '<br>Tax-exempt: ' + (o.taxExempt === true || o.taxExempt === 'TRUE' ? 'Yes' + (o.taxId ? ' · Federal tax ID: ' + esc(o.taxId) : '') + (o.taxFileUrl ? ' (<a href="' + esc(o.taxFileUrl) + '">certificate</a>)' : '') : 'No') +
    '<br>Payment: ' + esc(o.pay) + '</p>' +
    (o.notes ? '<p><b>Kitchen notes:</b> ' + esc(o.notes) + '</p>' : '') +
    (o.finalNotes ? '<p><b>Organizer notes:</b> ' + esc(o.finalNotes) + '</p>' : '');
  const table = '<table style="border-collapse:collapse;width:100%;max-width:640px;font-family:Arial,sans-serif;font-size:14px"><tr style="background:#53bdd7"><th style="padding:6px;text-align:left">Name (label)</th><th style="padding:6px;text-align:left">Meal</th><th style="padding:6px;text-align:right">Price</th></tr>' + rows +
    '<tr><td></td><td style="padding:6px;text-align:right"><b>Menu total</b></td><td style="padding:6px;text-align:right"><b>' + money(total) + '</b></td></tr></table>';

  const adminHtml = '<div style="font-family:Arial,sans-serif">' + info + '<h3>Kitchen count (' + items.length + ' items)</h3><ul>' + countRows + '</ul><h3>Meals by name</h3>' + table +
    '<p style="color:#555">Next: enter as a draft invoice in Toast (Maplewood › Catering), then send the invoice to ' + esc(o.email) + '.</p></div>';
  const opts = { htmlBody: adminHtml, cc: CC_EMAILS, replyTo: o.email, name: 'Revel Team Orders' };
  if (taxBlob) opts.attachments = [taxBlob];
  MailApp.sendEmail(ADMIN_EMAIL, 'Team order: ' + o.team + ' · ' + when + ' (' + items.length + ' items)', 'Open in an HTML email client.', opts);

  const custHtml = '<div style="font-family:Arial,sans-serif"><p>Hi ' + esc(o.organizer) + ',</p><p>Thanks! Revel Kitchen got your team order. We\'ll enter it and email you a Toast invoice to pay online. Every meal will be labeled with the name below.</p>' +
    info + table + '<p>Need a change? Just reply to this email.</p><p>Revel Kitchen</p></div>';
  MailApp.sendEmail(o.email, 'We got your Revel Kitchen team order: ' + o.team, 'Thanks! We got your order.', { htmlBody: custHtml, replyTo: ADMIN_EMAIL, name: 'Revel Kitchen' });
}
