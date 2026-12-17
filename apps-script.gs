// מדביקים בגיליון: הרחבות > Apps Script, ואז פריסה > פריסה חדשה > אפליקציית אינטרנט
// הרצה בתור: אני | למי יש גישה: כל אחד
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var data = JSON.parse(e.postData.contents);
    var list = (Array.isArray(data) ? data : [data]).slice(0, 100);
    var sh = SpreadsheetApp.getActive().getSheetByName('תשובות');
    var rows = list.map(function (r) {
      return [new Date(Number(r.at) || Date.now()), t(r.topic, 60), t(r.mode, 20), t(r.q, 400),
              t(r.given, 60), t(r.ans, 40), r.ok ? 'נכון' : 'טעות', r.first ? 'כן' : 'לא'];
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
// טקסט בלבד: חותך אורך ומונע שתא יתפרש כנוסחה
function t(v, n) {
  v = String(v == null ? '' : v).slice(0, n);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
