// Shared storage for the Zeytuna setup page (andresinp.github.io/zeytuna-setup).
// Bound to the Google Sheet "Zeytuna setup plan". Deployed as a web app (anyone).
// Data = JSON in the hidden "_data" tab; the "Plan" tab is rewritten for people who
// open the Sheet itself. Each POST changes ONE field, so two people editing different
// tasks never overwrite each other.

var MAX_TASKS = 30;
var FIELDS = { imp: 1, who: 1, hrs: 1, done: 1, doneAt: 1 };

function doGet() {
  return out(read());
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var req = JSON.parse(e.postData.contents);
    var s = read();
    if (Array.isArray(req.titles)) s.titles = req.titles.slice(0, MAX_TASKS).map(function (t) { return String(t).slice(0, 120); });
    if (req.path) apply(s, req.path, req.value);
    s.updated = Date.now();
    write(s);
    table(s);
    return out(s);
  } finally {
    lock.releaseLock();
  }
}

function apply(s, path, value) {
  if (!Array.isArray(path) || JSON.stringify(value === undefined ? null : value).length > 400) throw new Error("invalid");
  if (path.length === 1 && path[0] === "order") {
    if (!Array.isArray(value) || value.length > MAX_TASKS) throw new Error("invalid order");
    s.order = value.map(Number);
    return;
  }
  var i = Number(path[1]);
  if (path.length === 3 && path[0] === "tasks" && i >= 0 && i < MAX_TASKS && FIELDS[path[2]]) {
    s.tasks = s.tasks || {};
    s.tasks[i] = s.tasks[i] || {};
    s.tasks[i][path[2]] = value;
    return;
  }
  throw new Error("invalid path");
}

function sheet(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function read() {
  var v = sheet("_data").getRange("A1").getValue();
  try { return v ? JSON.parse(v) : { tasks: {}, updated: 0 }; } catch (err) { return { tasks: {}, updated: 0 }; }
}

function write(s) {
  var d = sheet("_data");
  d.getRange("A1").setValue(JSON.stringify(s));
  if (!d.isSheetHidden()) d.hideSheet();
}

function table(s) {
  var titles = s.titles || [];
  var order = s.order && s.order.length ? s.order : titles.map(function (_, i) { return i; });
  var rows = [["#", "Task", "Importance (1-5)", "Who", "Est. hours", "Done", "Done on"]];
  order.forEach(function (n, pos) {
    var t = (s.tasks && s.tasks[n]) || {};
    rows.push([pos + 1, titles[n] || "", t.imp || "", t.who || "", t.hrs || "", t.done ? "✓" : "", t.done && t.doneAt ? new Date(t.doneAt) : ""]);
  });
  var p = sheet("Plan");
  p.clearContents();
  p.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  p.getRange(1, 1, 1, rows[0].length).setFontWeight("bold");
  p.setFrozenRows(1);
}

function out(s) {
  return ContentService.createTextOutput(JSON.stringify(s)).setMimeType(ContentService.MimeType.JSON);
}
