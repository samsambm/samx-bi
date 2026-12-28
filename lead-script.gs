/** @OnlyCurrentDoc */
// Paste into the leads sheet: Extensions > Apps Script. Appends one row per form submission.
const SHEET_GID = 539507336;
const NOTIFY_EMAIL = 'samsambm@gmail.com';
const HEADERS = ['תאריך', 'שם', 'טלפון', 'שם חברה'];

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return reply(true); // hidden field that only bots fill in

  const name = clean(p.name);
  const company = clean(p.company);
  const phone = String(p.phone || '').replace(/[\s\-().]/g, '').replace(/^\+?972/, '0');
  if (name.length < 2 || !/^0(5\d{8}|7\d{8}|[23489]\d{7})$/.test(phone)) return reply(false);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()
      .find(function (s) { return s.getSheetId() === SHEET_GID; });
    const width = sheet.getLastColumn();
    const titles = width ? sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (t) { return t.trim(); }) : [];
    HEADERS.forEach(function (header) {
      if (titles.indexOf(header) === -1) {
        titles.push(header);
        sheet.getRange(1, titles.length).setValue(header);
      }
    });
    const values = { 'תאריך': new Date(), 'שם': name, 'טלפון': "'" + phone, 'שם חברה': company };
    sheet.appendRow(titles.map(function (t) { return t in values ? values[t] : ''; }));
  } finally {
    lock.releaseLock();
  }
  notify(name, phone, company);
  return reply(true);
}

// The lead is already saved, so a mail failure must not show the visitor an error.
function notify(name, phone, company) {
  const plain = function (text) { return text.replace(/^'/, ''); };
  try {
    MailApp.sendEmail(NOTIFY_EMAIL, 'ליד חדש מהאתר: ' + plain(name),
      'שם: ' + plain(name) + '\nטלפון: ' + phone + '\nשם חברה: ' + (plain(company) || '-'));
  } catch (error) {
    console.error(error);
  }
}

// Cut long input, and stop text such as "=..." from running as a formula in the sheet.
function clean(value) {
  const text = String(value || '').trim().slice(0, 80);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok })).setMimeType(ContentService.MimeType.JSON);
}
