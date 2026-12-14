// 묵호 여행 후기 저장소 (구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기)
function doGet(e) {
  var p = e.parameter || {};
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh.getRange('A:H').setNumberFormat('@');
    if (p.action === 'save' || p.action === 'delete') {
      var keys = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
      var row = -1;
      for (var i = 1; i < keys.length; i++) {
        if (String(keys[i][0]) === p.key) { row = i + 1; break; }
      }
      if (p.action === 'delete') {
        if (row > 0) sh.deleteRow(row);
      } else {
        var v = [p.key, p.id, p.date, p.place, p.who, String(p.r), p.txt || '', p.at];
        if (row > 0) sh.getRange(row, 1, 1, 8).setValues([v]);
        else sh.appendRow(v);
      }
    }
    var data = sh.getDataRange().getValues().slice(1);
    var rows = data.filter(function (r) { return r[0]; }).map(function (r) {
      return { id: String(r[1]), who: String(r[4]), r: Number(r[5]), txt: String(r[6]), at: String(r[7]) };
    });
    return out({ ok: true, rows: rows });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
