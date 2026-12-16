// 묵호 여행 저장소 (구글 시트 > 확장 프로그램 > Apps Script 에 붙여넣기)
// 첫 번째 시트: 후기 / '일정' 시트: 수정한 일정 (자동으로 만들어져요)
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
    return out({ ok: true, rows: rows(sh), plan: readPlan() });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'savePlan' && body.plan) {
      var ps = planSheet();
      ps.getRange('A1').setValue(JSON.stringify(body.plan));
      ps.getRange('B1').setValue(new Date());
    }
    return out({ ok: true, plan: readPlan() });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function rows(sh) {
  return sh.getDataRange().getValues().slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[1]), who: String(r[4]), r: Number(r[5]), txt: String(r[6]), at: String(r[7]) };
  });
}

function planSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ps = ss.getSheetByName('일정');
  if (!ps) { ps = ss.insertSheet('일정'); ps.getRange('A:A').setNumberFormat('@'); }
  return ps;
}

function readPlan() {
  var ps = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('일정');
  if (!ps) return null;
  var t = ps.getRange('A1').getValue();
  try { return t ? JSON.parse(t) : null; } catch (e) { return null; }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
