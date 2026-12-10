/**
 * BLOCKRUN – Empfang der anonymen Test-Statistik.
 * Jedes Event aus dem Spiel landet als eine Zeile im Tab "Events".
 * Die Tabs "Spieler" und "Auswertung" rechnen daraus automatisch.
 */
var SHEET_ID = '147Tgl8t3E4VRB9RQBxzSJb5u9nBPRc1N7DoTiv_SsUA';
var MAX_EVENTS = 50;

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Events');
    var data = JSON.parse(e.postData.contents);
    var list = (Array.isArray(data) ? data : [data]).slice(0, MAX_EVENTS);
    var rows = list.map(function (x) {
      return [new Date(), txt(x.pid), txt(x.sid), daySerial(x.day), txt(x.ev), txt(x.mode),
              num(x.round), num(x.score), num(x.total), txt(x.relics), txt(x.extra), txt(x.dev), txt(x.v)];
    });
    if (rows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    }
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

// Zum Prüfen im Browser: Die Web-App-URL zeigt diesen Text an.
function doGet() {
  return ContentService.createTextOutput('BLOCKRUN-Tracking ist aktiv.');
}

function txt(v) {
  v = String(v == null ? '' : v).slice(0, 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function num(v) {
  if (v === '' || v == null) return '';
  var n = Number(v);
  return isNaN(n) ? '' : n;
}

// "2026-12-10" -> Datumswert der Tabelle (Tage seit 30.12.1899), unabhängig von Zeitzonen
function daySerial(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return '';
  return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000;
}
