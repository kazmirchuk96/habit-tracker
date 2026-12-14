/**
 * Habit Tracker <-> Google Sheets bridge.
 *
 * Deploy this bound to the "Habit Tracker Data" spreadsheet as a Web App:
 *   Deploy -> New deployment -> type: Web app
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the resulting /exec URL and paste it into SHEET_API_URL in index.html.
 *
 * Storage model: three tabs, each fully rewritten on every save (fine for a
 * single-user personal tracker). "Habits" holds the habit list, "Logs" holds
 * one row per completed day, "Queue" holds the wheel's current pick queue.
 *
 * Only the columns listed below are persisted: any other field on a habit is
 * silently dropped. To store a new habit field, add a column to HABIT_HEADER
 * and handle it in both readState() and writeHabits().
 * "everyDays" (optional, positive integer) = "do this once every N days".
 * "category" (optional string) = a category the user picked by hand; empty means
 * "detect it automatically from the text" (done in the app, not here).
 * "archived" (optional boolean) = hidden from the list and the reel, history kept.
 * "paused" (optional boolean) = not planned and not drawn for now.
 * "once" (optional boolean) = a one-off task: the app hides it after it is done.
 * "minutes" (optional positive integer) = how long it takes, when set by hand.
 *
 * Writes are PATCHES ({patch: ...}), applied to the current sheet under a lock, so
 * two devices do not overwrite each other. A full-state POST from an old page is
 * refused. See applyPatch().
 *
 * Access key: if the project defines API_TOKEN (in Secret.js, which exists only in
 * the Apps Script project and is never committed), the key is enforced from the
 * first time a device presents it.
 *
 * "Notes" holds one optional note per habit per completed day. Like settings, a
 * save without a "notes" key leaves the tab untouched.
 *
 * "Settings" holds app-wide settings as key -> JSON value rows (currently only
 * "catColors": the colours the user picked for habit categories). A save that
 * carries no "settings" key leaves the tab untouched.
 */

var HABIT_HEADER = ['id', 'text', 'wheel', 'createdAt', 'everyDays', 'category', 'archived', 'paused', 'once', 'minutes'];

// A string starting with "=", "+", "-" or "@" would be run as a formula by Sheets
// (the plain-text column format does not stop that); a leading apostrophe does,
// and it is not part of the value that is read back.
function asText(v) {
  var s = String(v);
  return /^[=+\-@']/.test(s) ? "'" + s : s;
}

function isTrue(v) { return v === true || v === 'true' || v === 'TRUE'; }

function doGet(e) {
  if (!checkToken(e && e.parameter && e.parameter.token)) return jsonOutput({ error: 'unauthorized' });
  return jsonOutput(readState());
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  if (!checkToken(body.token)) return jsonOutput({ error: 'unauthorized' });
  // an old page would send its whole (possibly stale) state and overwrite everything
  if (!body.patch) return jsonOutput({ error: 'outdated' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    writeState(applyPatch(readState(), body.patch));
    SpreadsheetApp.flush();
    return jsonOutput({ ok: true, state: readState() });
  } finally {
    lock.releaseLock();
  }
}

function checkToken(token) {
  var secret = typeof API_TOKEN === 'string' ? API_TOKEN : '';
  if (!secret) return true;
  var props = PropertiesService.getScriptProperties();
  if (token === secret) {
    if (props.getProperty('tokenInUse') !== '1') props.setProperty('tokenInUse', '1');
    return true;
  }
  return props.getProperty('tokenInUse') !== '1';   // not enforced until a device has used the key
}

// Keep in step with applyPatch() in index.html.
function applyPatch(state, patch) {
  var h = patch.habits || {}, gone = {}, byId = {};
  (h.remove || []).forEach(function (id) { gone[id] = true; });
  state.habits = state.habits.filter(function (x) { return !gone[x.id]; });
  state.habits.forEach(function (x) { byId[x.id] = x; });
  (h.add || []).forEach(function (x) { if (x && x.id && !byId[x.id]) { state.habits.push(x); byId[x.id] = x; } });
  Object.keys(h.set || {}).forEach(function (id) {
    var target = byId[id];
    if (!target) return;
    var fields = h.set[id];
    Object.keys(fields).forEach(function (k) {
      if (k === 'id') return;
      if (fields[k] === null) delete target[k]; else target[k] = fields[k];
    });
  });
  Object.keys(gone).forEach(function (id) { delete state.logs[id]; delete state.notes[id]; });
  state.queue = state.queue.filter(function (id) { return byId[id]; });

  var logs = patch.logs || {};
  (logs.add || []).forEach(function (p) {
    if (!byId[p[0]]) return;
    var list = state.logs[p[0]] || (state.logs[p[0]] = []);
    if (list.indexOf(p[1]) === -1) { list.push(p[1]); list.sort(); }
  });
  (logs.remove || []).forEach(function (p) {
    var list = state.logs[p[0]];
    if (!list) return;
    var i = list.indexOf(p[1]);
    if (i !== -1) list.splice(i, 1);
    if (!list.length) delete state.logs[p[0]];
  });

  var q = patch.queue || {};
  state.queue = state.queue.filter(function (id) { return (q.remove || []).indexOf(id) === -1; });
  (q.add || []).forEach(function (id) { if (byId[id] && state.queue.indexOf(id) === -1) state.queue.push(id); });

  var n = patch.notes || {};
  (n.set || []).forEach(function (p) {
    if (byId[p[0]]) (state.notes[p[0]] || (state.notes[p[0]] = {}))[p[1]] = String(p[2]);
  });
  (n.remove || []).forEach(function (p) {
    if (!state.notes[p[0]]) return;
    delete state.notes[p[0]][p[1]];
    if (!Object.keys(state.notes[p[0]]).length) delete state.notes[p[0]];
  });

  if (patch.settings && typeof patch.settings === 'object') state.settings = patch.settings;
  return state;
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet(name, header) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
  }
  // Clean up the default "Sheet1" once we've created our own tabs.
  var stray = ss.getSheetByName('Sheet1');
  if (stray && ss.getSheets().length > 1) {
    var isEmpty = stray.getLastRow() === 0 && stray.getLastColumn() === 0;
    if (isEmpty) ss.deleteSheet(stray);
  }
  return sheet;
}

function readState() {
  var habitsSheet = getOrCreateSheet('Habits', HABIT_HEADER);
  var logsSheet = getOrCreateSheet('Logs', ['habitId', 'date']);
  var queueSheet = getOrCreateSheet('Queue', ['habitId']);

  var habits = [];
  var hVals = habitsSheet.getDataRange().getValues();
  for (var i = 1; i < hVals.length; i++) {
    var row = hVals[i];
    if (!row[0]) continue;
    var habit = {
      id: String(row[0]),
      text: String(row[1]),
      wheel: row[2] !== false && row[2] !== 'FALSE' && row[2] !== 'false',
      createdAt: row[3] instanceof Date
        ? Utilities.formatDate(row[3], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(row[3] || '')
    };
    var every = Number(row[4]);
    if (every >= 1 && Math.floor(every) === every) habit.everyDays = every;
    if (row[5]) habit.category = String(row[5]);
    if (isTrue(row[6])) habit.archived = true;
    if (isTrue(row[7])) habit.paused = true;
    if (isTrue(row[8])) habit.once = true;
    var minutes = Number(row[9]);
    if (minutes >= 1 && Math.floor(minutes) === minutes) habit.minutes = minutes;
    habits.push(habit);
  }

  var logs = {};
  var lVals = logsSheet.getDataRange().getValues();
  for (var i = 1; i < lVals.length; i++) {
    var row = lVals[i];
    if (!row[0] || !row[1]) continue;
    var hid = String(row[0]);
    var date = row[1] instanceof Date
      ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(row[1]);
    if (!logs[hid]) logs[hid] = [];
    logs[hid].push(date);
  }

  var queue = [];
  var qVals = queueSheet.getDataRange().getValues();
  for (var i = 1; i < qVals.length; i++) {
    if (qVals[i][0]) queue.push(String(qVals[i][0]));
  }

  // api: 2 tells the page that this script understands patches. A page must never
  // send a patch to an older script: it would read it as "no habits" and erase them.
  return { api: 2, habits: habits, logs: logs, queue: queue, settings: readSettings(), notes: readNotes() };
}

function writeState(state) {
  writeHabits(state.habits || []);
  writeLogs(state.logs || {});
  writeQueue(state.queue || []);
  if (state.settings && typeof state.settings === 'object') writeSettings(state.settings);
  if (state.notes && typeof state.notes === 'object') writeNotes(state.notes);
}

function readNotes() {
  var sheet = getOrCreateSheet('Notes', ['habitId', 'date', 'note']);
  var vals = sheet.getDataRange().getValues();
  var out = {};
  for (var i = 1; i < vals.length; i++) {
    var row = vals[i];
    if (!row[0] || !row[1] || row[2] === '') continue;
    var hid = String(row[0]);
    var date = row[1] instanceof Date
      ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(row[1]);
    if (!out[hid]) out[hid] = {};
    out[hid][date] = String(row[2]);
  }
  return out;
}

function writeNotes(notes) {
  var sheet = getOrCreateSheet('Notes', ['habitId', 'date', 'note']);
  sheet.clearContents();
  var rows = [['habitId', 'date', 'note']];
  Object.keys(notes).forEach(function (hid) {
    Object.keys(notes[hid] || {}).forEach(function (date) {
      rows.push([hid, date, asText(notes[hid][date])]);
    });
  });
  // plain text, so that a note like "=2+2" is never run as a formula
  sheet.getRange(1, 3, rows.length, 1).setNumberFormat('@');
  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
}

function readSettings() {
  var sheet = getOrCreateSheet('Settings', ['key', 'value']);
  var vals = sheet.getDataRange().getValues();
  var out = {};
  for (var i = 1; i < vals.length; i++) {
    if (!vals[i][0]) continue;
    try { out[String(vals[i][0])] = JSON.parse(String(vals[i][1])); } catch (e) {}
  }
  return out;
}

function writeSettings(settings) {
  var sheet = getOrCreateSheet('Settings', ['key', 'value']);
  sheet.clearContents();
  var rows = [['key', 'value']];
  Object.keys(settings).forEach(function (k) {
    rows.push([k, JSON.stringify(settings[k])]);
  });
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
}

function writeHabits(habits) {
  var sheet = getOrCreateSheet('Habits', HABIT_HEADER);
  sheet.clearContents();
  var rows = [HABIT_HEADER];
  habits.forEach(function (h) {
    rows.push([h.id, asText(h.text), h.wheel !== false, h.createdAt || '', h.everyDays || '', h.category || '', h.archived ? true : '', h.paused ? true : '', h.once ? true : '', h.minutes || '']);
  });
  sheet.getRange(1, 2, rows.length, 1).setNumberFormat('@');   // a habit name is never a formula
  sheet.getRange(1, 1, rows.length, HABIT_HEADER.length).setValues(rows);
}

function writeLogs(logs) {
  var sheet = getOrCreateSheet('Logs', ['habitId', 'date']);
  sheet.clearContents();
  var rows = [['habitId', 'date']];
  Object.keys(logs).forEach(function (hid) {
    (logs[hid] || []).forEach(function (d) {
      rows.push([hid, d]);
    });
  });
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
}

function writeQueue(queue) {
  var sheet = getOrCreateSheet('Queue', ['habitId']);
  sheet.clearContents();
  var rows = [['habitId']];
  queue.forEach(function (hid) {
    rows.push([hid]);
  });
  sheet.getRange(1, 1, rows.length, 1).setValues(rows);
}
