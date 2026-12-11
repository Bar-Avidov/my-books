/**
 * @OnlyCurrentDoc
 *
 * "הספרייה שלי" – גיבוי לגיליון הזה.
 * הסקריפט מקבל גישה רק לגיליון שהוא מחובר אליו, לא לשאר הדרייב.
 *
 * 1. החלף את הסיסמה למטה בסיסמה משלך (אותה סיסמה תוכנס גם באפליקציה).
 * 2. פרוס: Deploy > New deployment > Web app
 *    Execute as: Me    Who has access: Anyone
 */
const SECRET = 'CHANGE-ME';

const SHEET = 'ספרים';
const PREV_SHEET = 'גרסה קודמת';   // the list as it was before the last save
const COLS = ['isbn', 'title', 'author', 'publisher', 'year', 'pages', 'ebook', 'added', 'id', 'nliId', 'thumb'];
const HEAD = ['ISBN', 'שם הספר', 'סופר', 'הוצאה', 'שנה', 'עמודים', 'דיגיטלי', 'נוסף בתאריך', 'id', 'nliId', 'thumb'];
const HIDDEN_FROM = 9;              // id, nliId, thumb: technical columns, hidden

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'BAD_REQUEST' }); }
  if (SECRET === 'CHANGE-ME') return out({ ok: false, error: 'SECRET_NOT_SET' });
  if (!req || req.secret !== SECRET) return out({ ok: false, error: 'BAD_SECRET' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'load') {
      return out({ ok: true, books: readBooks(SHEET) });
    }
    if (req.action === 'save') {
      if (!Array.isArray(req.books)) return out({ ok: false, error: 'BAD_REQUEST' });
      const existing = readBooks(SHEET);
      // Protect against a wiped phone overwriting the backup with an empty list.
      if (req.books.length === 0 && existing.length > 0 && !req.force) {
        return out({ ok: false, error: 'REFUSE_EMPTY', remoteCount: existing.length });
      }
      if (existing.length) writeBooks(PREV_SHEET, existing);
      writeBooks(SHEET, req.books);
      return out({ ok: true, count: req.books.length, savedAt: new Date().toISOString() });
    }
    return out({ ok: false, error: 'BAD_ACTION' });
  } finally {
    lock.releaseLock();
  }
}

// Opening the URL in a browser shows that the backup is live.
function doGet() {
  return out({ ok: true, message: 'הגיבוי של "הספרייה שלי" פעיל' });
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function readBooks(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getValues();
  return rows
    .filter(r => r.some(c => c !== '' && c !== null))
    .map(r => {
      const b = {};
      COLS.forEach((c, i) => {
        const v = r[i] === null || r[i] === undefined ? '' : r[i];
        b[c] = c === 'ebook' ? (v === true || v === 'כן') : String(v).trim();
      });
      return b;
    });
}

function writeBooks(name, books) {
  const sh = getSheet(name);
  sh.clear();
  const rows = [HEAD].concat(books.map(b => COLS.map(c => {
    if (c === 'ebook') return b.ebook ? 'כן' : '';
    const v = b[c];
    return v === null || v === undefined ? '' : String(v);
  })));
  const range = sh.getRange(1, 1, rows.length, COLS.length);
  range.setNumberFormat('@');       // plain text: keeps ISBNs from turning into 9.78965E+12
  range.setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold');
  sh.setRightToLeft(true);
  sh.hideColumns(HIDDEN_FROM, COLS.length - HIDDEN_FROM + 1);
}
