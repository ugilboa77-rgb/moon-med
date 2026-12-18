/**
 * אוסף הגשות: משימה 2 אתגר 1 (פעילות 1) - מהירח לכדור הארץ ובחזרה
 * להדביק ב: גיליון Google > הרחבות > Apps Script
 */
const SHEET_NAME = 'הגשות';
const HEADERS = [
  'תאריך ושעה', 'שמות התלמידים', 'מצב קיצון על הירח', 'למה זה מסוכן',
  'בעיה דומה בכדור הארץ', 'איפה ולמי', 'פתרון קיים', 'איך הוא עובד',
  'תנאי ירח שמקשים', 'הצעה להתאמה לירח', 'מקורות', 'בדיקת אמינות',
  'ניקוד "בשר" (1-5)', 'הערות המורה'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet_();
    sh.appendRow([
      new Date(), c_(d.members), c_(d.condition), c_(d.danger),
      c_(d.earthProblem), c_(d.earthWho), c_(d.solution), c_(d.solutionHow),
      c_(d.moon), c_(d.adaptation), c_(d.sources), c_(d.checks), '', ''
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('ok');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setRightToLeft(true);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#ece7fb');
    sh.getRange('A:N').setWrap(true).setVerticalAlignment('top');
    sh.setColumnWidths(3, 9, 220);
  }
  return sh;
}

/** מנקה טקסט ומונע הזרקת נוסחאות לגיליון */
function c_(v) {
  let s = String(v == null ? '' : v).slice(0, 4000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** הריצו פעם אחת ידנית כדי לאשר הרשאות וליצור את הכותרות */
function setup() {
  getSheet_();
}
