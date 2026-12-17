/**
 * Volleyball Attendance - Google Sheet connector for the phone app.
 * Paste this into Extensions > Apps Script in your Sheet, then Deploy as a Web app
 * (Execute as: Me, Who has access: Anyone).
 * Data lives in the Google Sheet this script is attached to:
 *   "Groups"     : Group | Name             (your saved rosters)
 *   "Attendance" : Saved At | Session Date | Session Type | Group | Name | Status | Notes | Saved By
 */

var GROUPS_SHEET = 'Groups';
var ATTENDANCE_SHEET = 'Attendance';
var DEFAULT_GROUP = 'Cougars 2027';
var DEFAULT_ROSTER = [
  'Abby Dennis',
  'Celine Xue',
  'Dalilah Carlsonsosa',
  'Ella Tchoi',
  'Ghalla Albalooshi',
  'Juliette Lafleur',
  'Leilah Birth',
  'Maya Tam',
  'Olivia Da Luz',
  'Olivia Severson',
  'Pearl Monds',
  'Peyton Hystek',
  'Raha Afshar',
  'Wakana Yoshihiro'
];

/** The phone app talks to this script. Reads use GET, changes use POST. */
function doGet(e) {
  return handle_(e && e.parameter ? e.parameter : {});
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(body);
}

function handle_(p) {
  var result;
  try {
    switch (p.action) {
      case 'getGroups':     result = getGroups(); break;
      case 'getAttendance': result = getAttendance(p.date, p.group, p.type); break;
      case 'saveGroup':     result = saveGroup(p.group, p.names, p.oldName); break;
      case 'deleteGroup':   result = deleteGroup(p.group); break;
      case 'history':       result = getHistory(p.group); break;
      case 'submit':        result = submitAttendance(p.date, p.group, p.records, p.type); break;
      case 'ping':          setup(); result = 'ok'; break;
      default: throw new Error('Unknown action');
    }
    result = { ok: true, data: result };
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Creates the two tabs with headers if they don't exist yet. Safe to run any time. */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var g = ss.getSheetByName(GROUPS_SHEET);
  if (!g) {
    g = ss.insertSheet(GROUPS_SHEET);
    g.appendRow(['Group', 'Name']);
    g.setFrozenRows(1);
    g.getRange('1:1').setFontWeight('bold');
    // Start with the default team so the app is ready to use.
    g.getRange(2, 1, DEFAULT_ROSTER.length, 2)
      .setValues(DEFAULT_ROSTER.map(function (n) { return [DEFAULT_GROUP, n]; }));
  }
  var a = ss.getSheetByName(ATTENDANCE_SHEET);
  if (!a) {
    a = ss.insertSheet(ATTENDANCE_SHEET);
    a.appendRow(['Saved At', 'Session Date', 'Session Type', 'Group', 'Name', 'Status', 'Notes', 'Saved By']);
    a.setFrozenRows(1);
    a.getRange('1:1').setFontWeight('bold');
    a.getRange('B:B').setNumberFormat('@'); // keep dates as plain yyyy-MM-dd text
  } else if (clean_(a.getRange(1, 3).getValue()) !== 'Session Type') {
    // Sheet made by the first version: add the Session Type column.
    a.insertColumnAfter(2);
    a.getRange(1, 3).setValue('Session Type').setFontWeight('bold');
  }
  return true;
}

var setupDone_ = false;
function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (sh && setupDone_) return sh;
  setup(); setupDone_ = true; // only does work the first time or after an upgrade
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function dateKey_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(v).trim();
}

function clean_(s) {
  return String(s == null ? '' : s).trim();
}

/** Returns { "Group A": ["Name1", "Name2"], ... } */
function getGroups() {
  var sh = sheet_(GROUPS_SHEET);
  var out = {};
  var last = sh.getLastRow();
  if (last < 2) return out;
  var rows = sh.getRange(2, 1, last - 1, 2).getValues();
  rows.forEach(function (r) {
    var group = clean_(r[0]), name = clean_(r[1]);
    if (!group) return;
    if (!out[group]) out[group] = [];
    if (name) out[group].push(name);
  });
  return out;
}

/** Replaces a group's roster with the given names (creates the group if new). */
function saveGroup(groupName, names, oldName) {
  groupName = clean_(groupName);
  if (!groupName) throw new Error('Group name is required.');
  var seen = {};
  names = (names || []).map(clean_).filter(function (n) {
    var k = n.toLowerCase();
    if (!n || seen[k]) return false;
    seen[k] = true;
    return true;
  });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    removeGroupRows_(groupName);
    if (oldName && clean_(oldName) !== groupName) removeGroupRows_(clean_(oldName));
    var sh = sheet_(GROUPS_SHEET);
    if (names.length) {
      sh.getRange(sh.getLastRow() + 1, 1, names.length, 2)
        .setValues(names.map(function (n) { return [groupName, n]; }));
    } else {
      sh.appendRow([groupName, '']); // keep an empty group
    }
  } finally {
    lock.releaseLock();
  }
  return getGroups();
}

function deleteGroup(groupName) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    removeGroupRows_(clean_(groupName));
  } finally {
    lock.releaseLock();
  }
  return getGroups();
}

function removeGroupRows_(groupName) {
  var sh = sheet_(GROUPS_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return;
  var vals = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (clean_(vals[i][0]) === groupName) sh.deleteRow(i + 2);
  }
}

/** Returns saved attendance for a date + group: { "Name": {status, notes} } */
var SESSION_TYPES = ['Practice', 'S&A', 'Tournament', 'Other'];

function getAttendance(dateStr, groupName, type) {
  type = clean_(type);
  var sh = sheet_(ATTENDANCE_SHEET);
  var out = {};
  var last = sh.getLastRow();
  if (last < 2) return out;
  var rows = sh.getRange(2, 1, last - 1, 8).getValues();
  rows.forEach(function (r) {
    if (dateKey_(r[1]) === dateStr && clean_(r[2]) === type && clean_(r[3]) === groupName) {
      out[clean_(r[4])] = { status: clean_(r[5]), notes: clean_(r[6]) };
    }
  });
  return out;
}

/**
 * Saves attendance for one date + session type + group. Re-submitting the same combination
 * replaces the earlier entries, so corrections don't create duplicates.
 * records: [{name, status: "Yes"|"No"|"Late", notes}]
 */
function submitAttendance(dateStr, groupName, records, type) {
  dateStr = clean_(dateStr);
  type = clean_(type);
  if (SESSION_TYPES.indexOf(type) < 0) throw new Error('Pick a session type.');
  groupName = clean_(groupName);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) throw new Error('Pick a valid date.');
  if (!groupName) throw new Error('Pick a group.');
  var valid = { Yes: 1, No: 1, Late: 1 };
  records = (records || []).filter(function (r) { return r && valid[r.status]; });
  if (!records.length) throw new Error('Mark at least one person before submitting.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(ATTENDANCE_SHEET);
    var last = sh.getLastRow();
    if (last >= 2) {
      var vals = sh.getRange(2, 1, last - 1, 4).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        if (dateKey_(vals[i][1]) === dateStr && clean_(vals[i][2]) === type && clean_(vals[i][3]) === groupName) sh.deleteRow(i + 2);
      }
    }
    var now = new Date();
    var who = '';
    try { who = Session.getActiveUser().getEmail(); } catch (e) {}
    var rows = records.map(function (r) {
      return [now, dateStr, type, groupName, clean_(r.name), r.status,
              r.status === 'Yes' ? '' : clean_(r.notes), who];
    });
    var start = sh.getLastRow() + 1;
    sh.getRange(start, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, rows.length, 8).setValues(rows);
  } finally {
    lock.releaseLock();
  }
  return { saved: records.length };
}

/** All saved attendance for one group: [[date, type, name, status], ...] for the Stats screen. */
function getHistory(groupName) {
  groupName = clean_(groupName);
  var sh = sheet_(ATTENDANCE_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 8).getValues()
    .filter(function (r) { return clean_(r[3]) === groupName; })
    .map(function (r) { return [dateKey_(r[1]), clean_(r[2]), clean_(r[4]), clean_(r[5])]; });
}
