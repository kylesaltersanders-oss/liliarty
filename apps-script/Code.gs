// Google Apps Script backend for the Lily and Arty planner.
// Paste this into Extensions > Apps Script in the Google Sheet, then deploy as a web app.

const SHEET_NAME = 'Bookings';
const HEADERS = ['date', 'need', 'needTime', 'lily', 'from', 'to', 'hours', 'owed', 'note', 'updated', 'uber'];
const RATE = 45;
const UBER = 25;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_NAME);
  if (!s) {
    s = ss.insertSheet(SHEET_NAME);
    s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    s.getRange('A:A').setNumberFormat('@');
    s.getRange('E:F').setNumberFormat('@');
    s.getRange('H:H').setNumberFormat('$#,##0.00');
    s.setFrozenRows(1);
  }
  if (s.getRange(1, HEADERS.length).getValue() !== HEADERS[HEADERS.length - 1]) {
    s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const s = sheet_();
  const rows = s.getDataRange().getDisplayValues();
  const out = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    out[r[0]] = {
      need: r[1] === 'TRUE' || r[1] === 'true',
      needTime: r[2] || '',
      lily: r[3] || '',
      from: r[4] || '',
      to: r[5] || '',
      note: r[8] || '',
      uber: r[10] === 'TRUE' || r[10] === 'true'
    };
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
    const uber = b.uber === true && hours > 0;
    const row = [
      b.date,
      b.need === true,
      String(b.needTime || '').slice(0, 200),
      lily,
      time(b.from),
      time(b.to),
      Math.round(hours * 100) / 100,
      Math.round((hours * RATE + (uber ? UBER : 0)) * 100) / 100,
      String(b.note || '').slice(0, 500),
      new Date(),
      uber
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
