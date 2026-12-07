// Round-robin lead assignment — writes the employee name as a VALUE,
// so deleting a lead never changes other leads' assignments.
// Setup: open the Gym System sheet > Extensions > Apps Script,
// paste this code, Save. No trigger setup needed (a simple onEdit
// runs automatically on every edit).
var LEADS_TAB = 'Leads';
var TEAM_TAB = 'team sales';

function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== LEADS_TAB) return;
  if (e.range.getColumn() !== 1) return; // only when column A (Name) changes
  var ss = e.source;
  var leads = ss.getSheetByName(LEADS_TAB);
  var team = ss.getSheetByName(TEAM_TAB);
  if (!leads || !team) return;
  var teamLast = team.getLastRow();
  if (teamLast < 2) return;
  var names = team.getRange(2, 2, teamLast - 1, 1).getValues()
    .map(function (r) { return String(r[0] || '').trim(); })
    .filter(function (n) { return n; });
  if (!names.length) return;
  // Last assigned employee = bottom-most non-empty value in column F.
  var lastIdx = -1;
  var lastRow = leads.getLastRow();
  if (lastRow >= 2) {
    var assigned = leads.getRange(2, 6, lastRow - 1, 1).getValues()
      .map(function (r) { return String(r[0] || '').trim(); });
    for (var i = assigned.length - 1; i >= 0; i--) {
      var idx = names.indexOf(assigned[i]);
      if (idx !== -1) { lastIdx = idx; break; }
    }
  }
  var next = (lastIdx + 1) % names.length;
  var startRow = e.range.getRow();
  var numRows = e.range.getNumRows();
  for (var r = 0; r < numRows; r++) {
    var row = startRow + r;
    if (row < 2) continue;
    var name = String(leads.getRange(row, 1).getValue() || '').trim();
    var cur = String(leads.getRange(row, 6).getValue() || '').trim();
    if (name && !cur) {
      leads.getRange(row, 6).setValue(names[next]);
      next = (next + 1) % names.length;
    }
  }
}
