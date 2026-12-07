// Gym Leads mover — win-back / lapsed members.
// Paste into the SAME Apps Script project as gym-prices-apps-script.gs,
// BELOW the existing code, then Deploy > New version (same deployment).
// One redeploy covers both the sequential-ID change and this mover.
//
// What it does, every day at 1 AM (Africa/Cairo):
//   - finds Members whose EndDate is 14+ days past and who never renewed
//   - copies the row into a "Leads" tab (creates it with headers if missing)
//   - SAFE DEFAULT: keeps the row in Members and only sets Status to "Lapsed"
//     (so the MemberID and TelegramChatId are never lost, and the member
//     can come back on the same ID).
//   - only if DELETE_FROM_MEMBERS is changed to true does it delete the
//     row from Members instead — Abdelrhman's own call, not the default.
//
// Run testMoveExpiredToLeads() first (from the editor, View > Logs):
// it is a dry run — it logs who WOULD move and writes nothing.
// Then run setupLeads() once to install the daily 1 AM trigger.

var DELETE_FROM_MEMBERS = false; // false = keep as "Lapsed" (recommended). true = delete from Members.
var LEADS_AFTER_DAYS = 14;       // move only when EndDate is 14+ days past
var LEADS_ID_ = (typeof SHEET_ID !== 'undefined')
  ? SHEET_ID
  : '15z6xu9pu81lMXIn2T0Ny4NxLxKXNU7InN3jIfHG1hKY';

var LEADS_HEADERS_ = ['MemberID', 'Name', 'Phone', 'Plan', 'EndDate',
  'DaysSinceExpiry', 'LastAmount', 'TelegramChatId', 'DateMoved',
  'Status', 'Notes'];

function getLeadsSheet_(ss) {
  var leads = ss.getSheetByName('Leads');
  if (!leads) {
    leads = ss.insertSheet('Leads');
    leads.getRange(1, 1, 1, LEADS_HEADERS_.length).setValues([LEADS_HEADERS_]);
  }
  return leads;
}

// Find a column by any of the given header names (case-insensitive).
function colIdx_(headers, names) {
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').trim().toLowerCase();
    for (var j = 0; j < names.length; j++) {
      if (h === names[j].toLowerCase()) return i;
    }
  }
  return -1;
}

// Parse a date: a real Date object, "dd-MM-yyyy" display text
// (read the display text, not the raw value — Sheets once read
// "03-12-2026" as March 12), or "yyyy-MM-dd".
function parseLeadsDate_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  return null;
}

function fmtLeadsDMY_(d) {
  if (!d) return '';
  return ('0' + d.getDate()).slice(-2) + '-' +
    ('0' + (d.getMonth() + 1)).slice(-2) + '-' + d.getFullYear();
}

function moveExpiredToLeads(dryRun) {
  var ss = SpreadsheetApp.openById(LEADS_ID_);
  var members = ss.getSheetByName('Members');
  if (!members) return { ok: false, message: 'Tab "Members" not found.' };
  var leads = getLeadsSheet_(ss);

  // Plan lives only in Memberships (Members has no Plan column).
  // If that tab is missing, Plan is left blank instead of failing.
  var planById = {};
  var ms = ss.getSheetByName('Memberships');
  if (ms && ms.getLastRow() >= 2) {
    var mVals = ms.getDataRange().getValues();
    for (var mi = 1; mi < mVals.length; mi++) {
      var mid = String(mVals[mi][0] || '').trim();
      if (mid) planById[mid] = String(mVals[mi][1] || '');
    }
  }

  // LastAmount: last matching row in Payments, if that tab exists.
  var amountById = {};
  var pay = ss.getSheetByName('Payments');
  if (pay && pay.getLastRow() >= 2) {
    var pVals = pay.getDataRange().getValues();
    var pHead = pVals[0];
    var pId = colIdx_(pHead, ['MemberID']);
    var pAmt = colIdx_(pHead, ['Paid', 'Amount', 'LastAmount', 'Total', 'Price']);
    if (pId >= 0 && pAmt >= 0) {
      for (var pi = 1; pi < pVals.length; pi++) {
        var pid = String(pVals[pi][pId] || '').trim();
        if (pid) amountById[pid] = pVals[pi][pAmt];
      }
    }
  }

  var leadIds = {};
  if (leads.getLastRow() >= 2) {
    var lVals = leads.getRange(2, 1, leads.getLastRow() - 1, 1).getValues();
    for (var li = 0; li < lVals.length; li++) {
      leadIds[String(lVals[li][0] || '').trim()] = true;
    }
  }

  var lastRow = members.getLastRow();
  if (lastRow < 2) return { ok: true, moved: 0, message: 'No members.' };
  var headers = members.getRange(1, 1, 1, members.getLastColumn()).getValues()[0];
  var cId = colIdx_(headers, ['MemberID']);
  var cName = colIdx_(headers, ['Name']);
  var cPhone = colIdx_(headers, ['Phone']);
  var cEnd = colIdx_(headers, ['EndDate']);
  var cStatus = colIdx_(headers, ['Status']);
  var cChat = colIdx_(headers, ['TelegramChatId', 'ChatId', 'Telegram']);
  if (cId < 0 || cEnd < 0) {
    return { ok: false, message: 'Members tab is missing MemberID or EndDate column.' };
  }
  var rows = members.getRange(2, 1, lastRow - 1, members.getLastColumn()).getValues();
  var dispEnd = members.getRange(2, cEnd + 1, lastRow - 1, 1).getDisplayValues();

  var today = new Date(); today.setHours(0, 0, 0, 0);
  var moved = [];
  // Bottom-up so deleting a row never shifts the rows still to check.
  for (var i = rows.length - 1; i >= 0; i--) {
    var row = rows[i];
    var id = String(row[cId] || '').trim();
    if (!id) continue;
    var end = parseLeadsDate_(dispEnd[i][0]) || parseLeadsDate_(row[cEnd]);
    if (!end) continue;
    var days = Math.floor((today.getTime() - end.getTime()) / 86400000);
    if (days < LEADS_AFTER_DAYS) continue;
    var status = cStatus >= 0 ? String(row[cStatus] || '').trim() : '';
    if (status.toLowerCase() === 'lapsed' && leadIds[id]) continue;

    var leadRow = [id,
      cName >= 0 ? row[cName] : '',
      cPhone >= 0 ? row[cPhone] : '',
      planById[id] || '',
      fmtLeadsDMY_(end),
      days,
      (amountById[id] === undefined ? '' : amountById[id]),
      cChat >= 0 ? row[cChat] : '',
      fmtLeadsDMY_(today),
      'To contact',
      ''];
    if (!dryRun) {
      if (!leadIds[id]) {
        leads.appendRow(leadRow);
        leadIds[id] = true;
      }
      if (DELETE_FROM_MEMBERS) {
        members.deleteRow(i + 2);
      } else if (cStatus >= 0) {
        members.getRange(i + 2, cStatus + 1).setValue('Lapsed');
      }
    }
    moved.push({ MemberID: id, Name: cName >= 0 ? row[cName] : '', EndDate: fmtLeadsDMY_(end), DaysSinceExpiry: days });
  }
  return { ok: true, dryRun: !!dryRun, deleteFromMembers: DELETE_FROM_MEMBERS, moved: moved.length, members: moved };
}

// Dry run: logs who would move, writes nothing. Run this first.
function testMoveExpiredToLeads() {
  Logger.log(JSON.stringify(moveExpiredToLeads(true)));
}

// Run this ONCE from the editor to install the daily 1 AM trigger.
// Running it again just replaces the old trigger.
function createDailyLeadsTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'moveExpiredToLeads') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('moveExpiredToLeads').timeBased().everyDays(1).atHour(1).create();
}

function setupLeads() {
  var ss = SpreadsheetApp.openById(LEADS_ID_);
  getLeadsSheet_(ss);
  createDailyLeadsTrigger();
}
