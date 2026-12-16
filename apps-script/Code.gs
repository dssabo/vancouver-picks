// Vancouver picks backend. Bound to a Google Sheet; stores rows in a tab named "data" (path, json, ts).
var SHEET = "data";

function sh_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(["path", "json", "ts"]); }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  var rows = sh_().getDataRange().getValues();
  var res = { votes: {}, done: {}, pins: {}, ideas: {}, meta: {} };
  for (var i = 1; i < rows.length; i++) {
    var path = String(rows[i][0] || "");
    var k = path.indexOf("/");
    if (k < 0) continue;
    var col = path.slice(0, k), id = path.slice(k + 1);
    if (!res[col]) res[col] = {};
    try { res[col][id] = JSON.parse(rows[i][1]); } catch (e) {}
  }
  return out_(res);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var req = JSON.parse(e.postData.contents);
    var s = sh_();
    var rows = s.getDataRange().getValues();
    var at = -1;
    for (var i = 1; i < rows.length; i++) { if (rows[i][0] === req.path) { at = i + 1; break; } }
    if (req.op === "delete") {
      if (at > 0) s.deleteRow(at);
    } else if (req.op === "set") {
      var vals = [req.path, JSON.stringify(req.data), Date.now()];
      if (at > 0) s.getRange(at, 1, 1, 3).setValues([vals]); else s.appendRow(vals);
    } else {
      return out_({ ok: false, error: "bad op" });
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
