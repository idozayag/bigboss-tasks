/*
 * ביג בוס - הגשר בין אפליקציית המשימות לגיליון "משימות ביג בוס".
 * מדביקים את כל הקובץ הזה ב-Apps Script של הגיליון (הרחבות > Apps Script),
 * ופורסים כ-Web app: Execute as = Me, Who has access = Anyone.
 * אין כאן סיסמאות או מפתחות. הקישור שמקבלים בפריסה נשמר רק במכשירים שלך.
 */
var TAB = 'משימות';
var HEAD = ['id', 'משימה', 'קטגוריה', 'תאריך', 'שעה', 'עדיפות', 'בוצע', 'הערות', 'ביומן', 'נוצר', 'עודכן', 'הושלם'];
var COLS = HEAD.length;
var PR_HE = { high: 'דחוף', normal: 'רגיל', low: 'נמוך' };

function doGet(e) {
  return out_(guard_(function () { return { ok: true, tasks: readAll_(true).tasks }; }));
}

function doPost(e) {
  var body;
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: 'bad request' }); }
  return out_(guard_(function () {
    var ops = Array.isArray(body.ops) ? body.ops : [];
    var data = readAll_(false);
    ops.forEach(function (op) { apply_(data, op); });
    writeAll_(data);
    return { ok: true, tasks: data.rows.map(toTask_).filter(Boolean) };
  }));
}

/* Run this once from the editor (or just open the web app) to set up the sheet. */
function setup() { sheet_(); }

/* ---------- sheet ---------- */
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TAB);
  if (!sh) {
    var first = ss.getSheets()[0];
    if (first && first.getLastRow() === 0) { sh = first; sh.setName(TAB); }
    else sh = ss.insertSheet(TAB);
  }
  if (sh.getRange(1, 1).getValue() !== 'id') {
    ss.setSpreadsheetTimeZone('Asia/Jerusalem');
    sh.getRange(1, 1, 1, COLS).setValues([HEAD]).setFontWeight('bold').setBackground('#ffe6db');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    var n = sh.getMaxRows() - 1;
    sh.getRange(2, 1, n, 1).setNumberFormat('@');            // id
    sh.getRange(2, 4, n, 2).setNumberFormat('@');            // date, time as plain text
    sh.getRange(2, 10, n, 3).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(2, 3, n, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['קאדרים', 'הרצאות ותרגולים', 'מטלות'], true).setAllowInvalid(true).build());
    sh.getRange(2, 6, n, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['רגיל', 'דחוף', 'נמוך'], true).setAllowInvalid(true).build());
    sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 130); sh.setColumnWidth(8, 220);
    sh.getRange(1, 4).setNote('YYYY-MM-DD, למשל 2026-12-20. ריק = בלי תאריך');
    sh.getRange(1, 5).setNote('HH:MM, למשל 16:00. ריק = כל היום');
    sh.getRange(1, 1).setNote('בשורה חדשה אפשר להשאיר ריק. האפליקציה תמלא.');
  }
  return sh;
}

function readAll_(fillIds) {
  var sh = sheet_();
  var last = sh.getLastRow();
  var rows = [], shown = [];
  if (last > 1) {
    rows = sh.getRange(2, 1, last - 1, COLS).getValues();
    shown = sh.getRange(2, 1, last - 1, COLS).getDisplayValues();
  }
  var data = { sh: sh, rows: [], dirty: false };
  rows.forEach(function (r, i) {
    var row = r.slice();
    row.time_ = shown[i][4];
    data.rows.push(row);
  });
  var now = new Date();
  data.rows.forEach(function (row) {
    if (!String(row[1]).trim()) return;                        // empty line: leave it alone
    if (!String(row[0]).trim()) { row[0] = newId_(); data.dirty = true; }
    if (!(row[9] instanceof Date)) { row[9] = toDate_(row[9]) || now; data.dirty = true; }
  });
  if (fillIds && data.dirty) writeAll_(data);
  data.tasks = data.rows.map(toTask_).filter(Boolean);
  return data;
}

function writeAll_(data) {
  var sh = data.sh, last = sh.getLastRow();
  var rows = data.rows.filter(function (r) {
    return r.slice(0, COLS).some(function (v) { return v !== '' && v !== false && v != null; });
  }).map(function (r) { return r.slice(0, COLS); });
  if (last > 1) {
    sh.getRange(2, 1, last - 1, COLS).clearContent();
    sh.getRange(2, 7, last - 1, 1).clearDataValidations();
    sh.getRange(2, 9, last - 1, 1).clearDataValidations();
  }
  if (!rows.length) return;
  var need = rows.length + 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  sh.getRange(2, 1, rows.length, COLS).setValues(rows);
  var box = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sh.getRange(2, 7, rows.length, 1).setDataValidation(box);   // done
  sh.getRange(2, 9, rows.length, 1).setDataValidation(box);   // in calendar
}

/* ---------- changes from the app ---------- */
function apply_(data, op) {
  if (!op || typeof op !== 'object') return;
  var now = new Date();
  if (op.op === 'delete') {
    data.rows = data.rows.filter(function (r) { return String(r[0]) !== String(op.id); });
  } else if (op.op === 'upsert' && op.task && op.task.id) {
    var t = op.task, row = find_(data, t.id);
    var created = row ? (toDate_(row[9]) || now) : (toDate_(t.createdAt) || now);
    var wasDone = row ? bool_(row[6]) : false;
    var doneAt = t.done ? (row && wasDone && toDate_(row[11])) || toDate_(t.doneAt) || now : '';
    var fresh = fromTask_(t, created, now, doneAt);
    if (row) { for (var i = 0; i < COLS; i++) row[i] = fresh[i]; row.time_ = fresh[4]; }
    else data.rows.push(fresh);
  } else if (op.op === 'merge' && Array.isArray(op.tasks)) {
    op.tasks.forEach(function (t) {
      if (!t || !t.id || !String(t.title || '').trim()) return;
      if (find_(data, t.id)) return;
      var same = data.rows.some(function (r) {
        return String(r[1]).trim() === String(t.title).trim() && normDate_(r[3]) === (t.due || '');
      });
      if (same) return;
      data.rows.push(fromTask_(t, toDate_(t.createdAt) || now, now, t.done ? (toDate_(t.doneAt) || now) : ''));
    });
  }
}

function find_(data, id) {
  for (var i = 0; i < data.rows.length; i++) if (String(data.rows[i][0]) === String(id)) return data.rows[i];
  return null;
}

function fromTask_(t, created, updated, doneAt) {
  var due = normDate_(t.due);
  var row = [String(t.id), String(t.title || '').slice(0, 200), String(t.cat || ''), due,
    due ? normTime_(t.time) : '', PR_HE[t.priority] || 'רגיל', !!t.done, String(t.notes || ''),
    !!t.inCal, created, updated, doneAt || ''];
  row.time_ = row[4];
  return row;
}

function toTask_(r) {
  var title = String(r[1]).trim();
  if (!title || !String(r[0]).trim()) return null;
  var due = normDate_(r[3]);
  var done = bool_(r[6]);
  var created = toDate_(r[9]), updated = toDate_(r[10]), doneAt = toDate_(r[11]);
  return {
    id: String(r[0]).trim(), title: title, cat: String(r[2]).trim(), due: due,
    time: due ? normTime_(r.time_ !== undefined ? r.time_ : r[4]) : '',
    priority: prEn_(r[5]), done: done, notes: String(r[7] == null ? '' : r[7]),
    inCal: bool_(r[8]),
    createdAt: created ? created.getTime() : null,
    updatedAt: updated ? updated.getTime() : null,
    doneAt: done ? (doneAt || updated || created || new Date()).getTime() : null
  };
}

/* ---------- small helpers ---------- */
function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Jerusalem', 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim(), m;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if ((m = s.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{2}|\d{4})$/))) {
    var y = m[3].length === 2 ? '20' + m[3] : m[3];
    return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  }
  return '';
}
function normTime_(v) {
  var s = String(v == null ? '' : v).trim();
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return '';
  var h = +m[1];
  if (/pm/i.test(s) && h < 12) h += 12;
  if (/am/i.test(s) && h === 12) h = 0;
  return h > 23 || +m[2] > 59 ? '' : ('0' + h).slice(-2) + ':' + m[2];
}
function prEn_(v) {
  var s = String(v == null ? '' : v).trim();
  if (s === 'דחוף' || s === 'high' || s === 'גבוהה') return 'high';
  if (s === 'נמוך' || s === 'low' || s === 'נמוכה') return 'low';
  return 'normal';
}
function bool_(v) { return v === true || /^(true|כן|v|x|1|✓)$/i.test(String(v == null ? '' : v).trim()); }
function toDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (typeof v === 'number' && v > 1e11) return new Date(v);
  var s = String(v == null ? '' : v).trim();
  if (!s) return null;
  var d = new Date(s.replace(' ', 'T'));
  return isNaN(d.getTime()) ? null : d;
}
function newId_() { return 't' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

function guard_(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); return fn(); }
  catch (err) { return { ok: false, error: String(err && err.message || err) }; }
  finally { try { lock.releaseLock(); } catch (e) {} }
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
