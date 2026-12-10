/**
 * Punchlist sync. Lives inside the "Punchlist" Google Sheet (Extensions > Apps Script) and only touches that sheet.
 *
 * Tabs (row 1 = headers, any order):
 *   Tasks   For | Task | When | List | Important | Repeat | Done | Notes | ID
 *           One row per task. For = the person's first name. When = "2026-12-11 07:00" (or just a date, or empty).
 *           Claude Duet (or anyone) can add a row (leave ID empty), change any cell, tick Done, or delete the row.
 *           The Punchlist app on that person's phone matches it within about a minute, both ways.
 *   People  Name | Code
 *           Each person's private code. The app connects with it. Codes are made automatically for names without one.
 *
 * The app POSTs {code, ops:[{op:'up', cid, sid, task}, {op:'del', sid}]} and gets back every row for that person.
 * Deploy: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 */
var H = ['For', 'Task', 'When', 'List', 'Important', 'Repeat', 'Done', 'Notes', 'ID'];

function doGet(e) {
  var code = String((e && e.parameter && e.parameter.code) || '').trim();
  return out_({ me: code ? who_(code) : null });
}

function doPost(e) {
  var res;
  try { res = sync_(JSON.parse((e && e.postData && e.postData.contents) || '{}')); }
  catch (err) { res = { ok: false, error: 'Could not sync. Will try again.' }; }
  return out_(res);
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function setup() {
  var ss = SpreadsheetApp.getActive();
  tasks_(ss);
  var p = ss.getSheetByName('People');
  if (!p) { p = ss.insertSheet('People'); p.getRange(1, 1, 1, 2).setValues([['Name', 'Code']]).setFontWeight('bold'); p.setFrozenRows(1); p.setColumnWidth(1, 160); p.setColumnWidth(2, 160); }
  makeCodes();
}

/** Fills in a code for anyone on the People tab without one. */
function makeCodes() {
  var p = SpreadsheetApp.getActive().getSheetByName('People'); if (!p || p.getLastRow() < 2) return;
  var v = p.getRange(2, 1, p.getLastRow() - 1, 2).getValues();
  v.forEach(function (r, i) { if (String(r[0]).trim() && !String(r[1]).trim()) p.getRange(i + 2, 2).setValue(Utilities.getUuid().replace(/-/g, '').slice(0, 12)); });
}

function who_(code) {
  var p = SpreadsheetApp.getActive().getSheetByName('People'); if (!p || p.getLastRow() < 2) return null;
  var v = p.getRange(2, 1, p.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][1]).trim() && String(v[i][1]).trim() === code) return String(v[i][0]).trim();
  return null;
}

function tasks_(ss) {
  var sh = ss.getSheetByName('Tasks');
  if (!sh) {
    sh = ss.insertSheet('Tasks', 0);
    sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold'); sh.setFrozenRows(1);
    [80, 320, 140, 90, 85, 130, 60, 260, 110].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    sh.getRange('C2:C').setNumberFormat('@');
    var box = SpreadsheetApp.newDataValidation().requireCheckbox().build();  // checkboxes without values, so new rows go right under the list
    sh.getRange('E2:E').setDataValidation(box); sh.getRange('G2:G').setDataValidation(box);
  }
  return sh;
}

function sync_(b) {
  var me = who_(String(b.code || '').trim());
  if (!me) return { ok: false, me: null, error: 'This code no longer works.' };
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, me: me, error: 'Busy. Will try again.' };
  try {
    var sh = tasks_(ss);
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
    var col = {}; H.forEach(function (h) { var i = head.indexOf(h.toLowerCase()); if (i < 0) { i = head.length; head.push(h.toLowerCase()); sh.getRange(1, i + 1).setValue(h).setFontWeight('bold'); } col[h] = i; });
    var width = head.length, first = me.split(' ')[0].toLowerCase(), full = me.toLowerCase();
    var mine = function (v) { v = String(v || '').trim().toLowerCase(); return v === full || v === first || v.split(' ')[0] === first; };
    var read = function () {
      var last = sh.getLastRow(); if (last < 2) return [];
      var v = sh.getRange(2, 1, last - 1, width).getValues(), d = sh.getRange(2, 1, last - 1, width).getDisplayValues();
      return v.map(function (r, i) { return { row: i + 2, v: r, d: d[i] }; });
    };
    var rows = read(), byId = {};
    rows.forEach(function (r) { var id = String(r.v[col.ID] || '').trim(); if (id && mine(r.v[col.For])) byId[id] = r; });
    var put = function (a, task) {  // only the Punchlist columns; any extra columns someone adds are left alone
      a[col.Task] = String(task.t || '').slice(0, 300); a[col.When] = whenText_(task, tz);
      a[col.List] = String(task.list || ''); a[col.Important] = !!task.hi; a[col.Repeat] = String(task.rep || '');
      a[col.Done] = !!task.done; a[col.Notes] = String(task.notes || '').slice(0, 2000);
      return a;
    };
    var map = {}, dels = [], adds = [];
    (b.ops || []).slice(0, 500).forEach(function (o) {
      if (o.op === 'del') { var r = byId[o.sid]; if (r) dels.push(r.row); return; }
      if (o.op !== 'up' || !o.task) return;
      var r2 = o.sid && byId[o.sid];
      if (r2) { var a = put(r2.v.slice(), o.task); sh.getRange(r2.row, 1, 1, width).setValues([a]); r2.v = a; }
      else if (!o.sid) {
        var blank = []; for (var i = 0; i < width; i++) blank.push('');
        var id = newId_(), a2 = put(blank, o.task); a2[col.For] = me.split(' ')[0]; a2[col.ID] = id; adds.push(a2); map[o.cid] = id;
      }
    });
    dels.sort(function (x, y) { return y - x; }).forEach(function (r) { sh.deleteRow(r); });
    if (adds.length) sh.getRange(sh.getLastRow() + 1, 1, adds.length, width).setValues(adds);
    // Rows Duet (or someone) added by hand get an ID now.
    rows = read();
    var outRows = [];
    rows.forEach(function (r) {
      if (!mine(r.v[col.For]) || !String(r.v[col.Task] || '').trim()) return;
      var id = String(r.v[col.ID] || '').trim();
      if (!id) { id = newId_(); sh.getRange(r.row, col.ID + 1).setValue(id); }
      var w = r.v[col.When], wd = String(r.d[col.When] || '').trim(), at = null, allDay = false, raw = '';
      if (w instanceof Date) { at = w.getTime(); allDay = Utilities.formatDate(w, tz, 'HH:mm') === '00:00' && !/\d:\d/.test(wd); }
      else if (String(w || '').trim()) { var p = parseWhen_(String(w).trim(), tz); if (p) { at = p.at; allDay = p.allDay; } else raw = String(w).trim(); }
      outRows.push({ sid: id, t: String(r.v[col.Task]).trim(), due: at, allDay: allDay, whenText: raw, list: String(r.v[col.List] || '').trim(),
        hi: isTrue_(r.v[col.Important]), rep: String(r.v[col.Repeat] || '').trim(), done: isTrue_(r.v[col.Done]), notes: String(r.v[col.Notes] || '') });
    });
    return { ok: true, me: me, map: map, rows: outRows };
  } finally { lock.releaseLock(); }
}

function isTrue_(v) { return v === true || /^(true|yes|y|x|1|done)$/i.test(String(v).trim()); }
function newId_() { return 'T' + Utilities.getUuid().replace(/-/g, '').slice(0, 9); }

function whenText_(task, tz) {
  if (!task.due) return '';
  return Utilities.formatDate(new Date(task.due), tz, task.allDay ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm');
}

function parseWhen_(s, tz) {
  s = s.replace(/\s+/g, ' ').toUpperCase().replace(/([0-9])(AM|PM)$/, '$1 $2');
  var fm = [['yyyy-MM-dd HH:mm', 0], ["yyyy-MM-dd'T'HH:mm", 0], ['yyyy-MM-dd h:mm a', 0], ['M/d/yyyy h:mm a', 0], ['M/d/yyyy HH:mm', 0], ['yyyy-MM-dd', 1], ['M/d/yyyy', 1]];
  for (var i = 0; i < fm.length; i++) {
    try { var d = Utilities.parseDate(s.slice(0, 19), tz, fm[i][0]); if (d && !isNaN(d)) return { at: d.getTime(), allDay: !!fm[i][1] }; } catch (e) {}
  }
  return null;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Punchlist').addItem('Set up tabs and codes', 'setup').addItem('Make codes for new people', 'makeCodes').addToUi();
}
