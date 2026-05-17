// ── CONFIGURE THESE ─────────────────────────────────────────────
const MAIN_SHEET_NAME = 'Sheet1'; // Change to match your sheet's tab name
const HAS_HEADER_ROW  = true;     // Set false if row 1 is already a member
const PASSES_PER_BOOK = 50;
// ────────────────────────────────────────────────────────────────
//
// Expected sheet layout:
//   A: Member # (ID)
//   B: Member name
//   C: Pass range, e.g. "2101-2150"
//   D+: Used pass numbers (one per cell, appended as used)
//
// An "ActivityLog" sheet will be auto-created the first time a
// pass is logged — it stores timestamped entries for recent activity.

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Corporate Pass Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Returns array of { id, name, passRange, start, end, used, remaining }
function getMembers() {
  const rows = getMemberRows_();
  return rows.map(function(row) {
    const range = parseRange_(String(row[2]));
    const usedCount = row.slice(3).filter(function(c) { return c !== '' && c !== null; }).length;
    return {
      id:        String(row[0]),
      name:      String(row[1]),
      passRange: String(row[2]),
      start:     range.start,
      end:       range.end,
      used:      usedCount,
      remaining: PASSES_PER_BOOK - usedCount
    };
  });
}

// Logs a pass use. Returns { remaining, used } or throws on error.
function logPass(memberId, passNumber) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(MAIN_SHEET_NAME);
  const allRows = sheet.getDataRange().getValues();
  const dataStart = HAS_HEADER_ROW ? 1 : 0;

  // Find the member row (1-indexed for sheet operations)
  var sheetRowIndex = -1;
  var memberRow;
  for (var i = dataStart; i < allRows.length; i++) {
    if (String(allRows[i][0]) === String(memberId)) {
      sheetRowIndex = i + 1; // convert to 1-indexed
      memberRow = allRows[i];
      break;
    }
  }
  if (sheetRowIndex === -1) throw new Error('Member not found.');

  // Validate pass is in this member's range
  var range = parseRange_(String(memberRow[2]));
  if (passNumber < range.start || passNumber > range.end) {
    throw new Error('Pass #' + passNumber + ' is not in this member\'s range (' + memberRow[2] + ').');
  }

  // Check for duplicate
  var usedPasses = memberRow.slice(3).filter(function(c) { return c !== '' && c !== null; });
  if (usedPasses.map(Number).indexOf(passNumber) !== -1) {
    throw new Error('Pass #' + passNumber + ' has already been logged for this member.');
  }

  // Write to next empty column (D = column 4)
  var targetCol = 4;
  while (sheet.getRange(sheetRowIndex, targetCol).getValue() !== '') {
    targetCol++;
  }
  sheet.getRange(sheetRowIndex, targetCol).setValue(passNumber);

  // Append to activity log
  appendActivityLog_(memberRow[1], passNumber);

  var newUsed = usedPasses.length + 1;
  return {
    remaining: PASSES_PER_BOOK - newUsed,
    used:      newUsed
  };
}

// Returns last 10 activity log entries, most recent first
function getRecentLogs() {
  var logSheet = getOrCreateLogSheet_();
  var last = logSheet.getLastRow();
  if (last < 2) return [];
  var startRow = Math.max(2, last - 9);
  var numRows  = last - startRow + 1;
  return logSheet.getRange(startRow, 1, numRows, 3).getValues().reverse();
}

// ── Private helpers ───────────────────────────────────────────────

function getMemberRows_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MAIN_SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + MAIN_SHEET_NAME + '" not found. Check MAIN_SHEET_NAME in Code.gs.');
  var values = sheet.getDataRange().getValues();
  return HAS_HEADER_ROW ? values.slice(1) : values;
}

function parseRange_(str) {
  var parts = str.split('-');
  return { start: parseInt(parts[0]), end: parseInt(parts[1]) };
}

function getOrCreateLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName('ActivityLog');
  if (!log) {
    log = ss.insertSheet('ActivityLog');
    log.appendRow(['Timestamp', 'Member', 'Pass #']);
    log.setFrozenRows(1);
  }
  return log;
}

function appendActivityLog_(memberName, passNumber) {
  var log = getOrCreateLogSheet_();
  var ts  = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd hh:mm a');
  log.appendRow([ts, memberName, passNumber]);
}
