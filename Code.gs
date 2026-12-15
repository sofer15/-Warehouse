/**
 * יומן יציאות מחסן – צד שרת (Google Apps Script)
 * מדביקים את הקובץ הזה בעורך Apps Script של הגיליון (הרחבות > Apps Script).
 */

const CONFIG = {
  // סיסמה משותפת בין דף הסריקה לגיליון. החליפו לערך אקראי משלכם, ועדכנו אותו גם בדף הסריקה.
  API_KEY: 'CHANGE-ME-7f3k9q',
  LOG_SHEET: 'יציאות',
  WORKERS_SHEET: 'עובדים',
  ITEMS_SHEET: 'פריטים',
  TIMEZONE: 'Asia/Jerusalem'
};

const LOG_HEADERS = ['זמן סריקה', 'מק"ט / ברקוד', 'תיאור פריט', 'כמות', 'נלקח ע"י', 'הערה', 'התקבל בשרת', 'מזהה רישום'];

/** הריצו פעם אחת מתוך העורך: יוצר את הלשוניות והכותרות. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(CONFIG.TIMEZONE);

  const log = ensureSheet_(ss, CONFIG.LOG_SHEET, LOG_HEADERS);
  log.getRange('B:B').setNumberFormat('@');
  log.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  log.getRange('G:G').setNumberFormat('dd/MM/yyyy HH:mm:ss');

  const workers = ensureSheet_(ss, CONFIG.WORKERS_SHEET, ['שם', 'קוד אישי (PIN)', 'פעיל (כן/לא)']);
  workers.getRange('B:B').setNumberFormat('@');
  if (workers.getLastRow() === 1) {
    workers.getRange(2, 1, 1, 3).setValues([['עובד לדוגמה', '1234', 'כן']]);
  }

  const items = ensureSheet_(ss, CONFIG.ITEMS_SHEET, ['מק"ט / ברקוד', 'תיאור']);
  items.getRange('A:A').setNumberFormat('@');

  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.setRightToLeft(true);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function doGet() {
  return json_({ ok: true, service: 'warehouse-log' });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.key !== CONFIG.API_KEY) return json_({ ok: false, error: 'מפתח גישה שגוי' });

    const worker = findWorker_(String(body.pin || '').trim());
    if (!worker) return json_({ ok: false, error: 'קוד אישי לא מוכר או לא פעיל' });

    if (body.action === 'login') return json_({ ok: true, name: worker });
    if (body.action === 'scan') return json_(saveScans_(body.scans || [], worker));
    return json_({ ok: false, error: 'פעולה לא מוכרת' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function findWorker_(pin) {
  if (!pin) return null;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.WORKERS_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  for (const [name, p, active] of rows) {
    const isActive = !active || /^(כן|yes|y|true|1)$/i.test(String(active).trim());
    if (String(p).trim() === pin && isActive && name) return String(name).trim();
  }
  return null;
}

function itemLookup_() {
  const map = {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ITEMS_SHEET);
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues()
    .forEach(([code, desc]) => { if (code) map[String(code).trim()] = desc; });
  return map;
}

function saveScans_(scans, worker) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.LOG_SHEET);
    const last = sh.getLastRow();

    // מניעת כפילויות כשהטלפון שולח שוב את אותה סריקה (למשל אחרי ניתוק)
    const known = new Set();
    if (last > 1) {
      const from = Math.max(2, last - 2000);
      sh.getRange(from, 8, last - from + 1, 1).getValues().forEach(r => known.add(String(r[0])));
    }

    const items = itemLookup_();
    const now = new Date();
    const accepted = [];
    const rows = [];

    scans.forEach(s => {
      const id = String(s.id || '');
      const code = String(s.barcode || '').trim();
      const qty = Number(s.qty);
      if (!id) return;
      accepted.push(id); // גם רישום פגום מאושר כדי שלא יישאר תקוע בטלפון
      if (!code || !(qty > 0)) return;
      if (known.has(id)) return;
      known.add(id);
      const t = s.scannedAt ? new Date(s.scannedAt) : now;
      rows.push([isNaN(t) ? now : t, code, items[code] || '', qty, worker, String(s.note || '').slice(0, 500), now, id]);
    });

    if (rows.length) {
      const r = sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOG_HEADERS.length);
      sh.getRange(r.getRow(), 2, rows.length, 1).setNumberFormat('@');
      r.setValues(rows);
    }
    return { ok: true, accepted: accepted, added: rows.length };
  } finally {
    lock.releaseLock();
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
