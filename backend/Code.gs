// Backend for the yaempleo.com offer form. Runs in Google Apps Script.
// It contains no secrets: setup() creates the admin password and keeps it in Script Properties.
const OWNER = 'royal4domains@gmail.com';
const DAILY_LIMIT = 60;
const STATUSES = ['new', 'talking', 'closed'];

// Run once from the editor, then read the password in the execution log.
function setup() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SHEET')) {
    const book = SpreadsheetApp.create('yaempleo.com offers');
    book.getSheets()[0].appendRow(['id', 'date', 'name', 'email', 'usd', 'message', 'status']);
    p.setProperty('SHEET', book.getId());
  }
  if (!p.getProperty('KEY')) p.setProperty('KEY', (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 24));
  console.log('Admin password: ' + p.getProperty('KEY'));
}

function doPost(e) {
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'offer') out = addOffer(b);
    else if (!isAdmin(b.key)) out = { ok: false, error: 'auth' };
    else if (b.action === 'list') out = { ok: true, offers: listOffers() };
    else if (b.action === 'status') out = setStatus(b);
    else out = { ok: false, error: 'action' };
  } catch (err) {
    console.error(err);
    out = { ok: false, error: 'server' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function isAdmin(key) {
  const real = PropertiesService.getScriptProperties().getProperty('KEY');
  return !!real && typeof key === 'string' && key === real;
}

function sheet() {
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET')).getSheets()[0];
}

function clean(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }
// Stops a buyer's text from running as a spreadsheet formula.
function cell(v) { return /^[=+\-@\t\r']/.test(v) ? "'" + v : v; }

function addOffer(b) {
  if (b.website) return { ok: true }; // hidden field that only bots fill in
  const name = clean(b.name, 80).replace(/\s+/g, ' '), email = clean(b.email, 120), message = clean(b.message, 1000), usd = Number(b.usd);
  if (!name || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email) || !Number.isInteger(usd) || usd < 1 || usd > 1e8) return { ok: false, error: 'invalid' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = PropertiesService.getScriptProperties(), day = new Date().toISOString().slice(0, 10);
    const saved = (p.getProperty('COUNT') || '').split(':'), n = saved[0] === day ? Number(saved[1]) : 0;
    if (n >= DAILY_LIMIT) return { ok: false, error: 'limit' };
    sheet().appendRow([Utilities.getUuid(), new Date().toISOString(), cell(name), cell(email), usd, cell(message), 'new']);
    p.setProperty('COUNT', day + ':' + (n + 1));
  } finally { lock.releaseLock(); }

  try { // the offer is already saved, so a mail failure must not lose it
    MailApp.sendEmail({ to: OWNER, replyTo: email, subject: 'yaempleo.com offer: USD ' + usd,
      body: 'Name: ' + name + '\nEmail: ' + email + '\nOffer: USD ' + usd + '\n\n' + message + '\n\nAll offers: https://yaempleo.com/admin/' });
  } catch (err) { console.error(err); }
  return { ok: true };
}

function listOffers() {
  return sheet().getDataRange().getValues().slice(1).map(r => ({
    id: String(r[0]), date: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
    name: String(r[2]), email: String(r[3]), usd: Number(r[4]), message: String(r[5]), status: String(r[6])
  })).reverse();
}

function setStatus(b) {
  if (STATUSES.indexOf(b.status) < 0) return { ok: false, error: 'invalid' };
  const s = sheet(), i = s.getDataRange().getValues().findIndex((r, n) => n > 0 && String(r[0]) === b.id);
  if (i < 1) return { ok: false, error: 'missing' };
  s.getRange(i + 1, 7).setValue(b.status);
  return { ok: true };
}
