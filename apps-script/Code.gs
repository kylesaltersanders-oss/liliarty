// Google Apps Script backend for the Lily and Arty planner.
// Paste this into Extensions > Apps Script in the Google Sheet, then deploy as a web app.
// Any new fields the page sends are kept in the "extras" column, so page changes
// don't need another redeploy.

const SHEET_NAME = 'Bookings';
const HEADERS = ['date', 'need', 'needTime', 'lily', 'from', 'to', 'hours', 'owed', 'note', 'updated', 'uberTo', 'uberHome', 'extras'];
const KNOWN = ['date', 'need', 'needTime', 'lily', 'from', 'to', 'hours', 'owed', 'note', 'uberTo', 'uberHome', 'uber'];
const RATE = 45;
const UBER = 25;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.getRange('A:A').setNumberFormat('@');
    s.getRange('E:F').setNumberFormat('@');
    s.getRange('H:H').setNumberFormat('$#,##0.00');
    s.getRange('M:M').setNumberFormat('@');
    s.setFrozenRows(1);
  }
  if (s.getRange(1, HEADERS.length).getValue() !== HEADERS[HEADERS.length - 1]) {
    s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    s.getRange('M:M').setNumberFormat('@');
  }
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

const bool_ = v => v === 'TRUE' || v === 'true';

function doGet() {
  const s = sheet_();
  const rows = s.getDataRange().getDisplayValues();
  const out = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    let extras = {};
    try { extras = r[12] ? JSON.parse(r[12]) : {}; } catch (e) { extras = {}; }
    out[r[0]] = Object.assign(extras, {
      need: bool_(r[1]),
      needTime: r[2] || '',
      lily: r[3] || '',
      from: r[4] || '',
      to: r[5] || '',
      note: r[8] || '',
      uberTo: bool_(r[10]),
      uberHome: bool_(r[11])
    });
  }
  return json_(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(b.date)) return json_({ ok: false, error: 'bad date' });
    const lily = ['yes', 'no', 'maybe', ''].indexOf(b.lily) >= 0 ? b.lily : '';
    const time = t => (/^\d{2}:\d{2}$/.test(t || '') ? t : '');
    const hours = Math.max(0, Math.min(24, Number(b.hours) || 0));
    const uberTo = b.uberTo === true && hours > 0;
    const uberHome = b.uberHome === true && hours > 0;
    const extras = {};
    Object.keys(b).forEach(k => { if (KNOWN.indexOf(k) < 0) extras[k] = b[k]; });
    const row = [
      b.date,
      b.need === true,
      String(b.needTime || '').slice(0, 200),
      lily,
      time(b.from),
      time(b.to),
      Math.round(hours * 100) / 100,
      Math.round((hours * RATE + ((uberTo ? 1 : 0) + (uberHome ? 1 : 0)) * UBER) * 100) / 100,
      String(b.note || '').slice(0, 500),
      new Date(),
      uberTo,
      uberHome,
      JSON.stringify(extras).slice(0, 5000)
    ];
    const s = sheet_();
    const last = s.getLastRow();
    const dates = last > 1 ? s.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
    let idx = -1;
    for (let i = 0; i < dates.length; i++) if (dates[i][0] === b.date) { idx = i + 2; break; }
    if (idx === -1) idx = last + 1;
    s.getRange(idx, 1, 1, row.length).setValues([row]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
