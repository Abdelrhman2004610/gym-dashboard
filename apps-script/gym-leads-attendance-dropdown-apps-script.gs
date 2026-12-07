// Gym sheet API — reads the Gym System sheet and returns JSON.
// Deploy: open the Gym System sheet > Extensions > Apps Script, paste this
// file, Save, then Deploy > New deployment > Web app.
//   Execute as: Me
//   Who has access: Anyone
// Copy the /exec URL into APPS_SCRIPT_URL in gym-dashboard-fixed.html.
// Changing prices in the sheet needs no redeploy.
// After editing this code, redeploy as a NEW VERSION of the same deployment
// (Deploy > Manage deployments > edit > Version: New version > Deploy) —
// the /exec URL stays the same.

var SHEET_ID = '15z6xu9pu81lMXIn2T0Ny4NxLxKXNU7InN3jIfHG1hKY';

// ---- New-lead Telegram notification (Sales Bot) ----
// Sends the employee a Telegram message when a lead is assigned to them.
// SALES_BOT_TOKEN: get it from BotFather (@BotFather -> /mybots -> pick the
// sales bot -> API Token). Paste it here in the Apps Script editor — never
// share it in chat. If the token is empty / still the placeholder,
// notifications are skipped silently.
var SALES_BOT_TOKEN = 'PASTE_YOUR_SALES_BOT_TOKEN_HERE';

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  // Safe even when run from the editor (e is undefined there).
  var p = (e && e.parameter) || {};
  var action = String((p.action || 'prices')).toLowerCase();
  if (action === 'nextid') return getNextMemberId();
  return getPrices();
}

// GET ?action=nextid — next sequential MemberID: highest numeric
// MemberID in the Members tab only + 1. Payments and Leads are
// NOT checked. Starts at 10001 when the sheet is empty.
// 5 digits only, so it stops at 99999.
function getNextMemberId() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var maxId = 10000;
  ['Members'].forEach(function (tabName) {
    var sheet = ss.getSheetByName(tabName);
    if (!sheet) return;
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < values.length; i++) {
      var n = parseInt(String(values[i][0]).trim(), 10);
      if (!isNaN(n) && n > maxId && n <= 99999) maxId = n;
    }
  });
  if (maxId >= 99999) return json({ ok: false, message: 'No 5-digit IDs left (99999 reached).' });
  return json({ ok: true, nextId: maxId + 1 });
}

// GET ?action=prices (default) — prices + freeze days + spa sessions + invitations from the "prices" tab.
function getPrices() {
  var sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('prices');
  if (!sheet) return json({ ok: false, message: 'Tab "prices" not found — check the tab name in the sheet.' });
  var rows = sheet.getDataRange().getValues();
  var prices = {};
  var freeze = {};
  var spa = {};
  var invitation = {};
  for (var i = 1; i < rows.length; i++) {
    // Accept both spellings in column A: "1 month" / "monthly",
    // "3 month" / "3months", etc. — planKeyOf normalises them.
    var k = planKeyOf(rows[i][0]);
    if (!k) continue;
    freeze[k] = Number(rows[i][1] || 0); // عمود B
    spa[k] = Number(rows[i][2] || 0); // عمود C
    invitation[k] = Number(rows[i][3] || 0); // عمود D
    prices[k] = Number(rows[i][4] || 0); // عمود E
  }
  return json({ ok: true, prices: prices, freeze: freeze, spa: spa, invitation: invitation });
}

// Normalise a plan name to a key: 'monthly' / '1 month' -> 'monthly',
// '3months' / '3 month' -> '3months', '6months' -> '6months', 'yearly' / '1 year' -> 'yearly'.
function planKeyOf(plan) {
  var p = String(plan || '').trim().toLowerCase().replace(/\s+/g, '');
  if (p === 'monthly' || p === '1month') return 'monthly';
  if (p === '3months' || p === '3month') return '3months';
  if (p === '6months' || p === '6month') return '6months';
  if (p === 'yearly' || p === '1year') return 'yearly';
  return p;
}

// Freeze limit per plan, read live from the "prices" tab (column B).
function getFreezeLimits(ss) {
  var limits = {};
  var sheet = ss.getSheetByName('prices');
  if (!sheet) return limits;
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var k = planKeyOf(rows[i][0]);
    if (!k) continue;
    limits[k] = Number(rows[i][1] || 0);
  }
  return limits;
}

// "03-12-2026" or a Date object -> Date at midnight. Returns null when it cannot parse.
// String dates use the same smart rule as parseDMYText (see above).
function toDate(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) {
    return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  }
  var p = parseDMYText(v);
  if (p) return p;
  var d = new Date(v);
  return isNaN(d) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function fmtDMY(d) {
  return ('0' + d.getDate()).slice(-2) + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + d.getFullYear();
}

// Strict date parse from the TEXT as shown in the sheet.
// The gym system writes dd-MM-yyyy, but Sheets sometimes displays
// MM-DD-yyyy ("11-28-2025"). Rule: if the 2nd number is > 12 it must
// be the day, so read it as MM-DD-yyyy; otherwise read dd-MM-yyyy.
// This stops "11-28-2025" being read as month 28 (which JavaScript
// rolls over to 2027, so it looked like the future and never deleted).
function parseDMYText(s) {
  var m = String(s || '').trim().match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (!m) return null;
  var a = +m[1], b = +m[2], y = +m[3];
  if (b > 12 && a <= 12) return new Date(y, a - 1, b); // MM-DD-yyyy
  return new Date(y, b - 1, a); // DD-MM-yyyy
}

// Debug: run once, then open Executions and click the row to see the logs.
// It shows what Sheets really stores in L2 vs what you see on screen.
function debugFreezeEnd() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var members = ss.getSheetByName('Members');
  var cell = members.getRange('L2');
  var raw = cell.getValue();
  var disp = cell.getDisplayValue();
  Logger.log('L2 raw=' + raw + ' | type=' + typeof raw + ' | isDate=' + Object.prototype.toString.call(raw));
  Logger.log('L2 display=' + disp + ' | numberFormat=' + cell.getNumberFormat());
  Logger.log('locale=' + ss.getSpreadsheetLocale() + ' | sheetTZ=' + ss.getSpreadsheetTimeZone() + ' | scriptTZ=' + Session.getScriptTimeZone());
  Logger.log('parsed from display (dd-MM)=' + parseDMYText(disp) + ' | parsed from raw=' + toDate(raw) + ' | today=' + new Date());
}

// Daily job: if a member's FreezeEnd (column L) is today or already passed,
// clear it — the freeze is over on that day itself, as requested.
// Uses <= today. The earlier bug was NOT this comparison — it was Sheets
// reading "03-12-2026" as March 12. That is fixed by reading the display
// text as dd-MM-yyyy (see parseDMYText below).
function clearExpiredFreeze() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
  if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  var members = ss.getSheetByName('Members');
  if (!members) return;
  var lastRow = members.getLastRow();
  if (lastRow < 2) return;
  var today = new Date(); today.setHours(0, 0, 0, 0);
  // Read the DISPLAY text, not the Date object: "03-12-2026" as shown
  // is dd-MM-yyyy in this system, even if Sheets stored it as March 12.
  var values = members.getRange(2, 12, lastRow - 1, 1).getDisplayValues(); // column L = FreezeEnd
  for (var i = 0; i < values.length; i++) {
    var d = parseDMYText(values[i][0]);
    if (!d) continue;
    if (d.getTime() <= today.getTime()) {
      members.getRange(i + 2, 12).setValue('');
    }
  }
}

// Daily job: if a member's EndDate (column G) is today or already passed,
// set Status (column H) to Inactive — same idea as clearExpiredFreeze.
// Only flips Active -> Inactive, never touches other statuses.
// Uses <= today, so it flips on the EndDate day itself.
function updateExpiredStatus() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
  if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  var members = ss.getSheetByName('Members');
  if (!members) return;
  var lastRow = members.getLastRow();
  if (lastRow < 2) return;
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var endValues = members.getRange(2, 7, lastRow - 1, 1).getDisplayValues(); // column G = EndDate
  var statusValues = members.getRange(2, 8, lastRow - 1, 1).getValues(); // column H = Status
  for (var i = 0; i < endValues.length; i++) {
    var status = String(statusValues[i][0] || '').trim();
    if (status.toLowerCase() !== 'active') continue;
    var d = parseDMYText(endValues[i][0]);
    if (!d) continue;
    if (d.getTime() <= today.getTime()) {
      members.getRange(i + 2, 8).setValue('Inactive');
    }
  }
}

// Run this ONCE from the editor to install the daily 1 AM trigger for
// updateExpiredStatus. Running it again just replaces the old trigger.
function createDailyStatusTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'updateExpiredStatus') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('updateExpiredStatus').timeBased().everyDays(1).atHour(1).create();
}

// Run this ONCE from the editor to install the daily 1 AM trigger for
// clearExpiredFreeze. Running it again just replaces the old trigger.
function createDailyFreezeTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'clearExpiredFreeze') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('clearExpiredFreeze').timeBased().everyDays(1).atHour(1).create();
}

// Test trigger: runs every time the sheet is opened / reloaded.
// Apps Script runs any function named onOpen automatically on open/reload,
// so just refreshing the sheet clears any FreezeEnd that is today or past.
// No trigger setup needed for this one.
function onOpen(e) {
  clearExpiredFreeze();
  updateExpiredStatus();
  addExpiredToLeads();
  fillLeadIds();
}

// Installable on-open trigger (runs with authorization). Run this once from
// the editor if the simple onOpen above does not clear on reload.
function createOnOpenTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'clearExpiredFreeze' && triggers[i].getEventType() === ScriptApp.EventType.ON_OPEN) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('clearExpiredFreeze').forSpreadsheet(SHEET_ID).onOpen().create();
}

// One-time setup: installs all triggers at once — the daily 1 AM triggers
// for clearExpiredFreeze, updateExpiredStatus and addExpiredToLeads,
// and the installable on-open trigger. Select this function in the editor
// and click Run once, then allow the permissions.
function setupFreezeTriggers() {
  createDailyFreezeTrigger();
  createDailyStatusTrigger();
  createDailyExpiredLeadsTrigger();
  createOnOpenTrigger();
}


// Clients count (team sales, column C) — by Apps Script, not a formula.
// Counts, for each salesperson, the leads in the Leads tab whose
// ID (Leads column G, the TelegramChatId) matches that person AND whose
// Status is "Joined". Counted by ID, not by name — the Assigned To names
// can be shortened ("youssef") and never match the full team name
// ("youssef yasser"), which is why only Abdelrhman got a count before.
//
// REPLACE your old onEdit with the one below (do not keep two onEdit
// functions). Then run createLeadsChangeTrigger() ONCE from the editor
// so row deletions also update the counts (onEdit does not fire when
// you delete a row).
var LEADS_TAB = 'Leads';
var TEAM_TAB = 'team sales';
var ATTENDANCE_TAB = 'Sales Attendance';

// Names of the people who attended TODAY (from the Sales Attendance tab),
// unique, in first-attendance order. Returns [] when nobody attended yet.
// Sales Attendance columns: A Id, B Name, C Date, D Time.
function getTodayAttendees(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var att = ss.getSheetByName(ATTENDANCE_TAB);
  if (!att) return [];
  var lastRow = att.getLastRow();
  if (lastRow < 2) return [];
  var today = new Date(); today.setHours(0, 0, 0, 0);
  // B = Name, C = Date (display text, dd-MM-yyyy).
  var rows = att.getRange(2, 2, lastRow - 1, 2).getDisplayValues();
  var seen = {};
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var name = String(rows[i][0] || '').trim();
    var d = toDate(rows[i][1]);
    if (!name || !d) continue;
    if (d.getTime() !== today.getTime()) continue;
    if (seen[name]) continue;
    seen[name] = true;
    out.push(name);
  }
  return out;
}

// Name -> Id (TelegramChatId) from Sales Attendance. Keys are lowercase
// full names AND first names, so an Assigned To of "youssef" finds
// "youssef yasser". The Id is the same for a person every day, so this
// reads ALL attendance rows, not just today's.
function getAttendanceIdMap(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var att = ss.getSheetByName(ATTENDANCE_TAB);
  if (!att) return {};
  var lastRow = att.getLastRow();
  if (lastRow < 2) return {};
  var rows = att.getRange(2, 1, lastRow - 1, 2).getValues(); // A Id, B Name
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var id = rows[i][0];
    var name = String(rows[i][1] || '').trim();
    if (!name || id === '' || id === null || id === undefined) continue;
    var key = name.toLowerCase();
    if (map[key] === undefined) map[key] = id;
    var first = key.split(/\s+/)[0];
    if (first && map[first] === undefined) map[first] = id;
  }
  return map;
}

function findAttendanceId(name, map) {
  if (!name || !map) return '';
  var key = String(name).trim().toLowerCase();
  if (!key) return '';
  if (map[key] !== undefined) return map[key];
  var first = key.split(/\s+/)[0];
  if (first && map[first] !== undefined) return map[first];
  return '';
}

// Name -> Id (TelegramChatId) from the permanent "team sales" tab
// (A TelegramChatId, B Name). Keys are lowercase full names AND first
// names, so an Assigned To of "youssef" finds "youssef yasser" and
// "youssef yasser" finds "youssef". Unlike Sales Attendance, this tab
// is never cleared, so IDs keep resolving after the daily clear.
function getTeamIdMap(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var team = ss.getSheetByName(TEAM_TAB);
  if (!team) return {};
  var lastRow = team.getLastRow();
  if (lastRow < 2) return {};
  var rows = team.getRange(2, 1, lastRow - 1, 2).getValues(); // A Id, B Name
  var map = {};
  for (var i = 0; i < rows.length; i++) {
    var id = rows[i][0];
    var name = String(rows[i][1] || '').trim();
    if (!name || id === '' || id === null || id === undefined) continue;
    var key = name.toLowerCase();
    if (map[key] === undefined) map[key] = id;
    var first = key.split(/\s+/)[0];
    if (first && map[first] === undefined) map[first] = id;
  }
  return map;
}

// Name -> Id, permanent source first (team sales) then Sales Attendance
// as a supplement for any name the team roster does not have. Use this
// everywhere an Assigned To name is resolved to an Id — resolving from
// Sales Attendance alone breaks every morning when it is cleared.
function getIdMap(ss) {
  var map = getTeamIdMap(ss);
  var att = getAttendanceIdMap(ss);
  for (var k in att) {
    if (map[k] === undefined) map[k] = att[k];
  }
  return map;
}

// Round-robin assignment for leads with a Name but no Assigned To.
// Used by onEdit (manual typing) AND onChangeLeads (rows added by n8n/API).
// onEdit does NOT fire on API writes, so without this the guests added by
// the invitation workflow would stay unassigned.
// Run it directly from the editor (no argument needed) to assign the rows
// that are already in the sheet.
//
// Assignees are the people who attended TODAY (Sales Attendance), not the
// whole team roster — so leads only go to whoever actually showed up.
// When nobody attended yet today it falls back to the full team roster
// so leads are not stuck unassigned.
function assignUnassignedLeads(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var leads = ss.getSheetByName(LEADS_TAB);
  if (!leads) return;
  var names = getTodayAttendees(ss);
  if (!names.length) {
    var team = ss.getSheetByName(TEAM_TAB);
    if (!team) return;
    var teamLast = team.getLastRow();
    if (teamLast < 2) return;
    names = team.getRange(2, 2, teamLast - 1, 1).getValues()
      .map(function (r) { return String(r[0] || '').trim(); })
      .filter(function (n) { return n; });
  }
  if (!names.length) return;
  var idMap = getIdMap(ss);
  var lastRow = leads.getLastRow();
  if (lastRow < 2) return;
  var rows = leads.getRange(2, 1, lastRow - 1, 6).getValues();
  // Last assigned employee = bottom-most non-empty value in column F.
  var lastIdx = -1;
  for (var i = rows.length - 1; i >= 0; i--) {
    var idx = names.indexOf(String(rows[i][5] || '').trim());
    if (idx !== -1) { lastIdx = idx; break; }
  }
  var next = (lastIdx + 1) % names.length;
  for (var j = 0; j < rows.length; j++) {
    var name = String(rows[j][0] || '').trim();
    var cur = String(rows[j][5] || '').trim();
    if (name && !cur) {
      leads.getRange(j + 2, 6).setValue(names[next]);
      var newId = findAttendanceId(names[next], idMap);
      if (newId !== '') leads.getRange(j + 2, 7).setValue(newId);
      // Notify the employee on Telegram (sales bot). Wrapped so a send
      // failure never breaks the assignment. Works when this runs from the
      // installable onChange trigger (leads from n8n/dashboard). A plain
      // onEdit (simple trigger) cannot call UrlFetchApp, so a lead typed by
      // hand in the sheet may not notify.
      if (newId !== '') {
        try {
          sendLeadNotification({
            name: rows[j][0],
            phone: rows[j][1],
            type: rows[j][2],
            date: rows[j][4]
          }, newId);
        } catch (notifyErr) {}
      }
      next = (next + 1) % names.length;
    }
  }
}

// Phone to international format (+20...) so Telegram makes it tappable.
function formatLeadPhone(p) {
  var d = String(p || '').replace(/\D/g, '');
  if (!d) return '';
  if (d.length === 10 && d.charAt(0) === '1') d = '0' + d;
  if (d.length === 11 && d.slice(0, 2) === '01') return '+20' + d.slice(1);
  if (d.length === 12 && d.slice(0, 2) === '20') return '+' + d;
  return d;
}

// Leads Type (social(Facebook), walkin, ...) -> readable source line.
function formatLeadType(type) {
  var t = String(type || '').trim();
  var low = t.toLowerCase();
  if (low === 'social(facebook)') return 'Social media - Facebook';
  if (low === 'social(instagram)') return 'Social media - Instagram';
  if (low === 'walkin') return 'Walk in';
  if (low === 'salescall') return 'Sales call';
  if (low === 'dayuse') return 'Day use';
  if (low === 'invitation') return 'Invitation';
  if (low === 'expiredmembership') return 'Expired membership';
  return t;
}

// The message the employee gets when a lead is assigned to them.
// lead: { name, phone, type, date } — read from the Leads row.
function buildLeadMessage(lead) {
  var name = String(lead.name || '').trim();
  var phone = formatLeadPhone(lead.phone);
  var source = formatLeadType(lead.type);
  var date = String(lead.date || '').trim();
  var lines = [
    'ليد جديد ليك!',
    '',
    'الاسم: ' + name,
    'التليفون: ' + phone,
    'المصدر: ' + source,
    'التاريخ: ' + date,
    '',
    'كلموه بسرعة!'
  ];
  return lines.join('\n');
}

// Sends the new-lead message to one employee (their TelegramChatId).
// Returns true on HTTP 200, false otherwise. Never throws.
function sendLeadNotification(lead, chatId) {
  if (!chatId || !SALES_BOT_TOKEN || SALES_BOT_TOKEN.indexOf('PASTE_YOUR') === 0) return false;
  try {
    var url = 'https://api.telegram.org/bot' + SALES_BOT_TOKEN + '/sendMessage';
    var payload = { chat_id: String(chatId), text: buildLeadMessage(lead) };
    var resp = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    return resp.getResponseCode() === 200;
  } catch (e) {
    return false;
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== LEADS_TAB) return;
  var ss = e.source;
  // If the Assigned To (column F) was just picked/typed, fill the ID
  // column (G) for that row (resolved from team sales).
  if (e.range.getColumn() === 6 && e.range.getRow() >= 2) {
    var assignee = String(e.range.getValue() || '').trim();
    var rowId = assignee ? findAttendanceId(assignee, getIdMap(ss)) : '';
    // Only write when resolved — never clear the stored Id.
    if (rowId !== '') sheet.getRange(e.range.getRow(), 7).setValue(rowId);
  }
  // Assign any leads with a Name but no Assigned To (round-robin).
  assignUnassignedLeads(ss);
  // Any edit in the Leads tab can change the Joined counts — recompute them.
  updateClientsCounts(ss);
}

// Recompute every salesperson's Clients count from the Leads tab and
// write it as a plain value into team sales column C.
// Counts by ID: a lead counts for the person whose TelegramChatId (team
// sales column A) matches the lead's ID (Leads column G) AND whose Status
// is "Joined". If a lead has no ID yet, its Assigned To name is resolved
// to an ID through Sales Attendance as a fallback.
function updateClientsCounts(ss) {
  var leads = ss.getSheetByName(LEADS_TAB);
  var team = ss.getSheetByName(TEAM_TAB);
  if (!leads || !team) return;
  var teamLast = team.getLastRow();
  if (teamLast < 2) return;
  var teamRows = team.getRange(2, 1, teamLast - 1, 1).getValues(); // A TelegramChatId
  var counts = {};
  teamRows.forEach(function (r) {
    var id = r[0];
    if (id !== '' && id !== null && id !== undefined) counts[String(id).trim()] = 0;
  });
  var idMap = getIdMap(ss);
  var lastRow = leads.getLastRow();
  if (lastRow >= 2) {
    var rows = leads.getRange(2, 1, lastRow - 1, 7).getValues(); // A..G
    for (var i = 0; i < rows.length; i++) {
      var status = String(rows[i][3] || '').trim().toLowerCase(); // D Status
      if (status !== 'joined') continue;
      var leadId = rows[i][6]; // G ID
      var k = (leadId === '' || leadId === null || leadId === undefined) ? '' : String(leadId).trim();
      if (!k) {
        // No ID yet — resolve the Assigned To name to an ID.
        var assignee = String(rows[i][5] || '').trim(); // F Assigned To
        k = assignee ? findAttendanceId(assignee, idMap) : '';
      }
      if (k && counts.hasOwnProperty(k)) counts[k]++;
    }
  }
  var out = teamRows.map(function (r) {
    var id = r[0];
    var k = (id === '' || id === null || id === undefined) ? '' : String(id).trim();
    return [k ? (counts[k] || 0) : 0];
  });
  team.getRange(2, 3, out.length, 1).setValues(out);
}

// Fill the Leads ID column (G) for every row that has an Assigned To (F).
// Backfills the rows that were assigned before this was added, and keeps
// G in sync. Only writes when the value actually differs, so it never
// triggers a change loop. Never clears an existing Id: when a name cannot
// be resolved it is left alone (the Id lives in team sales, not in the
// daily-cleared Sales Attendance).
function fillLeadIds(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var leads = ss.getSheetByName(LEADS_TAB);
  if (!leads) return;
  var lastRow = leads.getLastRow();
  if (lastRow < 2) return;
  var idMap = getIdMap(ss);
  var rows = leads.getRange(2, 1, lastRow - 1, 7).getValues(); // A..G
  for (var i = 0; i < rows.length; i++) {
    var assignee = String(rows[i][5] || '').trim(); // F
    var curId = rows[i][6]; // G
    var wantId = assignee ? findAttendanceId(assignee, idMap) : '';
    // Never clear an existing Id: if the name cannot be resolved (e.g.
    // Sales Attendance was just cleared), leave the stored Id alone.
    if (!wantId) continue;
    var curStr = (curId === null || curId === undefined) ? '' : String(curId);
    if (curStr !== String(wantId)) {
      leads.getRange(i + 2, 7).setValue(wantId);
    }
  }
}

// Refresh the "Assigned To" dropdown in the Leads tab (column F) so it
// lists the people who attended TODAY (Sales Attendance), not the whole
// team sales roster. Falls back to the team roster when nobody attended
// yet. Runs on sheet open and on every sheet change (so it refreshes
// when someone checks in with /attend). Skips the write when the
// dropdown already lists exactly these names.
function updateLeadsDropdown(ss) {
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
    if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  }
  var leads = ss.getSheetByName(LEADS_TAB);
  if (!leads) return;
  var names = getTodayAttendees(ss);
  if (!names.length) {
    var team = ss.getSheetByName(TEAM_TAB);
    if (team && team.getLastRow() >= 2) {
      names = team.getRange(2, 2, team.getLastRow() - 1, 1).getValues()
        .map(function (r) { return String(r[0] || '').trim(); })
        .filter(function (n) { return n; });
    }
  }
  if (!names.length) return;
  var current = leads.getRange(2, 6).getDataValidation();
  if (current && current.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    var vals = current.getCriteriaValues();
    var cur = (vals && vals[0]) || [];
    var same = cur.length === names.length;
    if (same) {
      for (var k = 0; k < cur.length; k++) {
        if (String(cur[k]) !== names[k]) { same = false; break; }
      }
    }
    if (same) return;
  }
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(names, true)
    .setAllowInvalid(false)
    .build();
  // Column F, rows 2..1000 (covers future leads too).
  leads.getRange(2, 6, 999, 1).setDataValidation(rule);
}

// Normalise a phone to 11 digits starting with 01. The Members Phone
// column is text, but some rows were stored as a number, so getValues()
// returns 1016267533 (the leading 0 is already gone). Strip non-digits,
// and if it is 10 digits starting with 1, put the 0 back.
function normalizePhone(p) {
  var d = String(p || '').replace(/\D/g, '');
  if (d.length === 10 && d.charAt(0) === '1') d = '0' + d;
  return d;
}

// Daily / on-open job: members whose EndDate passed 14 days ago go to the
// Leads tab as ExpiredMembership, so the sales team can win them back.
// Runs on sheet open (onOpen) and daily at 1 AM (createDailyExpiredLeadsTrigger).
// Adds a row: Name | Phone | ExpiredMembership | New | today (dd-MM-yyyy) | (empty).
// Dedup is by phone number ONLY: if the (normalised) phone already exists
// anywhere in the Leads tab, the member is NOT added again — so two members
// sharing a phone, or a member already in Leads as an Invitation guest,
// never produce a duplicate row.
// Does NOT delete or change the member's row — it only adds a Leads row.
// After adding, it assigns the new leads (round-robin) and recounts Clients.
function addExpiredToLeads() {
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
  if (!ss) ss = SpreadsheetApp.openById(SHEET_ID);
  var members = ss.getSheetByName('Members');
  var leads = ss.getSheetByName(LEADS_TAB);
  if (!members || !leads) return;
  var lastRow = members.getLastRow();
  if (lastRow < 2) return;
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var cutoff = new Date(today); cutoff.setDate(cutoff.getDate() - 14);
  // Members rows: A MemberID, B Name, C Phone, D Plan, E Birthday,
  // F StartDate, G EndDate, H Status.
  var values = members.getRange(2, 1, lastRow - 1, 8).getValues();
  var endDisplay = members.getRange(2, 7, lastRow - 1, 1).getDisplayValues(); // G = EndDate
  // Phones already in Leads (any Type) — normalised, so a row stored
  // without the leading 0 still matches.
  var existing = {};
  var leadsLast = leads.getLastRow();
  if (leadsLast >= 2) {
    var leadRows = leads.getRange(2, 1, leadsLast - 1, 6).getValues();
    for (var i = 0; i < leadRows.length; i++) {
      var ep = normalizePhone(leadRows[i][1]);
      if (ep) existing[ep] = true;
    }
  }
  var added = 0;
  var dateStr = fmtDMY(today);
  for (var j = 0; j < values.length; j++) {
    var status = String(values[j][7] || '').trim().toLowerCase();
    if (status !== 'active' && status !== 'inactive') continue;
    var end = parseDMYText(endDisplay[j][0]);
    if (!end) continue;
    if (end.getTime() > cutoff.getTime()) continue; // not 14 days past yet
    var name = String(values[j][1] || '').trim();
    var phone = normalizePhone(values[j][2]);
    if (!name || !phone) continue;
    if (existing[phone]) continue; // phone already in Leads — do not add again
    // Write the phone with a leading apostrophe so Sheets stores it as TEXT
    // and keeps the leading 0. Without it, appendRow parses "01016267533"
    // as a number and stores 1016267533. (Same trick the register
    // workflow uses for the Members Phone column.)
    leads.appendRow([name, "'" + phone, 'ExpiredMembership', 'New', dateStr, '']);
    existing[phone] = true;
    added++;
  }
  if (added > 0) {
    assignUnassignedLeads(ss);
    updateClientsCounts(ss);
  }
}

// Run this ONCE from the editor to install the daily 1 AM trigger for
// addExpiredToLeads. Running it again just replaces the old trigger.
function createDailyExpiredLeadsTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'addExpiredToLeads') ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('addExpiredToLeads').timeBased().everyDays(1).atHour(1).create();
}

// Fires on row insert/delete (and other structural changes) — onEdit does
// NOT fire when a row is added by the API (n8n), so this is what assigns
// the guests the invitation workflow appends to the Leads tab.
// It also keeps the Clients counts right after a deletion.
// Skips FORMAT changes so it does not re-trigger itself in a loop.
function onChangeLeads(e) {
  if (!e || !e.source) return;
  var t = e.changeType || '';
  if (t === 'FORMAT' || t === 'OTHER') return;
  assignUnassignedLeads(e.source);
  updateClientsCounts(e.source);
  fillLeadIds(e.source);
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
