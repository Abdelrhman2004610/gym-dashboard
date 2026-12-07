// Clients count (team sales, column C) — by Apps Script, not a formula.
// Counts, for each salesperson, the leads in the Leads tab whose
// Assigned To is that person AND whose Status is "Joined".
//
// REPLACE your old onEdit with the one below (do not keep two onEdit
// functions). Then run createLeadsChangeTrigger() ONCE from the editor
// so row deletions also update the counts (onEdit does not fire when
// you delete a row).
var LEADS_TAB = 'Leads';
var TEAM_TAB = 'team sales';

function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== LEADS_TAB) return;
  var ss = e.source;
  if (e.range.getColumn() === 1) {
    // Round-robin assignment — only when column A (Name) changes.
    var leads = ss.getSheetByName(LEADS_TAB);
    var team = ss.getSheetByName(TEAM_TAB);
    if (leads && team) {
      var teamLast = team.getLastRow();
      if (teamLast >= 2) {
        var names = team.getRange(2, 2, teamLast - 1, 1).getValues()
          .map(function (r) { return String(r[0] || '').trim(); })
          .filter(function (n) { return n; });
        if (names.length) {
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
      }
    }
  }
  // Any edit in the Leads tab can change the Joined counts — recompute them.
  updateClientsCounts(ss);
}

// Recompute every salesperson's Clients count from the Leads tab and
// write it as a plain value into team sales column C.
function updateClientsCounts(ss) {
  var leads = ss.getSheetByName(LEADS_TAB);
  var team = ss.getSheetByName(TEAM_TAB);
  if (!leads || !team) return;
  var teamLast = team.getLastRow();
  if (teamLast < 2) return;
  var names = team.getRange(2, 2, teamLast - 1, 1).getValues()
    .map(function (r) { return String(r[0] || '').trim(); });
  var counts = {};
  names.forEach(function (n) { if (n) counts[n] = 0; });
  var lastRow = leads.getLastRow();
  if (lastRow >= 2) {
    var rows = leads.getRange(2, 1, lastRow - 1, 6).getValues();
    for (var i = 0; i < rows.length; i++) {
      var status = String(rows[i][3] || '').trim().toLowerCase();
      var assignee = String(rows[i][5] || '').trim();
      if (status === 'joined' && assignee && counts.hasOwnProperty(assignee)) {
        counts[assignee]++;
      }
    }
  }
  var out = names.map(function (n) { return [counts[n] || 0]; });
  team.getRange(2, 3, out.length, 1).setValues(out);
}

// Fires on row insert/delete (and other structural changes) — onEdit does
// NOT fire when you delete a row, so this keeps the Clients counts right
// after a deletion too.
function onChangeLeads(e) {
  if (!e || !e.source) return;
  updateClientsCounts(e.source);
}

// Run this ONCE from the editor to install the change trigger for the
// Clients counts. Running it again just replaces the old trigger.
// (Uses SHEET_ID from the prices script in the same project.)
function createLeadsChangeTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onChangeLeads') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('onChangeLeads').forSpreadsheet(SHEET_ID).onChange().create();
}
