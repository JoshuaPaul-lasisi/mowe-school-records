/*
  School records: Google Sheets storage.

  Paste this whole file into the school's Google Sheet
  (Extensions, then Apps Script), save, then follow the steps
  in "Settings and backup" on the records page.

  Each kind of record gets its own tab. Staff can read the tabs
  freely. Please don't rename the header row or change the
  "Record ID" column.
*/

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('School records')
    .addItem('Set or change the password', 'setPassword')
    .addToUi();
}

function setPassword() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Set the password',
    'Type a password for the records page. Staff will type it once on each computer or phone.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var pw = r.getResponseText().trim();
  if (pw.length < 6) { ui.alert('Please use at least 6 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('PASSWORD', pw);
  ui.alert('Password saved. Keep it somewhere safe.');
}

function doGet() {
  return out({ ok: true, message: 'The school records storage is working.' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return out({ ok: false, error: 'bad-request' }); }

  var pw = PropertiesService.getScriptProperties().getProperty('PASSWORD');
  if (!pw) return out({ ok: false, error: 'no-password' });
  if (req.password !== pw) return out({ ok: false, error: 'wrong-password' });

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return out({ ok: false, error: 'busy' });
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    switch (req.action) {
      case 'ping': return out({ ok: true });
      case 'load': return out({ ok: true, data: loadAll(ss, req.tabs) });
      case 'upsert': upsert(ss, req.tab, req.records); return out({ ok: true });
      case 'remove': removeIds(ss, req.tab, req.ids); return out({ ok: true });
      case 'settings': writeSettings(ss, req.settings); return out({ ok: true });
      case 'replaceAll': replaceAll(ss, req.tabs, req.data, req.settings); return out({ ok: true });
      default: return out({ ok: false, error: 'unknown-action' });
    }
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function newId() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

function ensureRows(sh, n) {
  var max = sh.getMaxRows();
  if (n > max) sh.insertRowsAfter(max, n - max);
}

function ensureCols(sh, n) {
  var max = sh.getMaxColumns();
  if (n > max) sh.insertColumnsAfter(max, n - max);
}

/* Finds which column holds each field. The field key is kept as a note on the header cell. */
function headerMap(sh, spec) {
  var lastCol = sh.getLastColumn();
  var keys = lastCol ? sh.getRange(1, 1, 1, lastCol).getNotes()[0].map(String) : [];
  var labels = lastCol ? sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0] : [];
  var map = {};
  keys.forEach(function (k, i) { if (k && map[k] === undefined) map[k] = i; });
  spec.columns.forEach(function (c) {
    if (map[c[0]] !== undefined) return;
    var li = labels.indexOf(c[1]);
    if (li >= 0 && !keys[li]) { map[c[0]] = li; keys[li] = c[0]; sh.getRange(1, li + 1).setNote(c[0]); }
  });
  spec.columns.forEach(function (c) {
    if (map[c[0]] !== undefined) return;
    var col = Math.max(keys.length, labels.length);
    ensureCols(sh, col + 1);
    sh.getRange(1, col + 1).setNumberFormat('@').setValue(c[1]).setNote(c[0])
      .setFontWeight('bold').setBackground('#e8f3ec');
    keys[col] = c[0]; labels[col] = c[1]; map[c[0]] = col;
  });
  if (sh.getFrozenRows() < 1) sh.setFrozenRows(1);
  return { map: map, width: Math.max(keys.length, labels.length) };
}

function cellValue(v, isNum) {
  if (v === null || v === undefined || v === '') return '';
  if (isNum) {
    var n = Number(String(v).replace(/,/g, ''));
    return isNaN(n) ? String(v) : n;
  }
  var s = Array.isArray(v) ? v.join(',') : String(v);
  return /^[=+]/.test(s) ? "'" + s : s;
}

function upsert(ss, spec, records) {
  if (!records || !records.length) return;
  var sh = ss.getSheetByName(spec.name) || ss.insertSheet(spec.name);
  var h = headerMap(sh, spec);
  var last = sh.getLastRow();
  var ids = last > 1 ? sh.getRange(2, h.map.id + 1, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
  var appendRows = [], appendFmts = [];
  records.forEach(function (rec) {
    var idx = ids.indexOf(String(rec.id));
    var row, fmt;
    if (idx >= 0) {
      var range = sh.getRange(idx + 2, 1, 1, h.width);
      row = range.getValues()[0];
      fmt = range.getNumberFormats()[0];
    } else {
      row = []; fmt = [];
      for (var i = 0; i < h.width; i++) { row.push(''); fmt.push('@'); }
    }
    spec.columns.forEach(function (c) {
      var col = h.map[c[0]];
      row[col] = cellValue(rec[c[0]], c[2]);
      fmt[col] = c[2] ? '#,##0.##' : '@';
    });
    if (idx >= 0) {
      var r = sh.getRange(idx + 2, 1, 1, h.width);
      r.setNumberFormats([fmt]);
      r.setValues([row]);
    } else {
      appendRows.push(row); appendFmts.push(fmt);
      ids.push(String(rec.id));
    }
  });
  if (appendRows.length) {
    var start = Math.max(sh.getLastRow(), 1) + 1;
    ensureRows(sh, start + appendRows.length);
    var ar = sh.getRange(start, 1, appendRows.length, h.width);
    ar.setNumberFormats(appendFmts);
    ar.setValues(appendRows);
  }
}

function removeIds(ss, spec, ids) {
  var sh = ss.getSheetByName(spec.name);
  if (!sh || !ids || !ids.length) return;
  var h = headerMap(sh, spec);
  var last = sh.getLastRow();
  if (last < 2) return;
  var col = sh.getRange(2, h.map.id + 1, last - 1, 1).getDisplayValues();
  var rows = [];
  col.forEach(function (r, i) { if (ids.indexOf(r[0]) >= 0) rows.push(i + 2); });
  ensureRows(sh, last + 1);
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
}

function loadAll(ss, tabs) {
  var data = {}, empty = true;
  var tz = ss.getSpreadsheetTimeZone();
  Object.keys(tabs).forEach(function (key) {
    var spec = tabs[key];
    var sh = ss.getSheetByName(spec.name);
    data[key] = [];
    if (!sh) return;
    var h = headerMap(sh, spec);
    var last = sh.getLastRow();
    if (last < 2) return;
    var range = sh.getRange(2, 1, last - 1, h.width);
    var raw = range.getValues(), shown = range.getDisplayValues();
    shown.forEach(function (v, i) {
      if (v.every(function (x) { return x === ''; })) return;
      var id = v[h.map.id];
      if (!id) {
        id = newId();
        sh.getRange(i + 2, h.map.id + 1).setNumberFormat('@').setValue(id);
      }
      var o = { id: id };
      spec.columns.forEach(function (c) {
        var k = c[0];
        if (k === 'id' || k.charAt(0) === '_') return;
        var col = h.map[k], rv = raw[i][col], x;
        if (rv instanceof Date) x = Utilities.formatDate(rv, tz, 'yyyy-MM-dd');
        else if (c[2] && typeof rv === 'number') x = rv;
        else x = v[col];
        if (typeof x === 'string' && x.charAt(0) === "'") x = x.slice(1);
        o[k] = x;
      });
      data[key].push(o);
      empty = false;
    });
  });
  data.settings = readSettings(ss);
  data.empty = empty && !data.settings;
  return data;
}

function readSettings(ss) {
  var sh = ss.getSheetByName('Settings');
  if (!sh || sh.getLastRow() < 2) return null;
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  var o = {};
  vals.forEach(function (r) {
    if (!r[0]) return;
    try { o[r[0]] = JSON.parse(r[1]); } catch (e) { o[r[0]] = r[1]; }
  });
  return o;
}

function writeSettings(ss, settings) {
  var sh = ss.getSheetByName('Settings') || ss.insertSheet('Settings');
  sh.clearContents();
  var rows = [['Setting', 'Value (change these on the records page, not here)']];
  Object.keys(settings || {}).forEach(function (k) { rows.push([k, JSON.stringify(settings[k])]); });
  ensureRows(sh, rows.length + 1);
  var r = sh.getRange(1, 1, rows.length, 2);
  r.setNumberFormat('@');
  r.setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#e8f3ec');
  sh.setFrozenRows(1);
}

function replaceAll(ss, tabs, data, settings) {
  Object.keys(tabs).forEach(function (key) {
    var spec = tabs[key];
    var sh = ss.getSheetByName(spec.name) || ss.insertSheet(spec.name);
    sh.clear();
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearNote();
    headerMap(sh, spec);
    upsert(ss, spec, (data && data[key]) || []);
  });
  writeSettings(ss, settings || {});
}
