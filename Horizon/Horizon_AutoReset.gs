/**
 * Horizon — Google Sheets Auto-Reset & Auto-Timestamp for Recurring Tasks.
 *
 * Setup (one-time in Google Sheets):
 *   1. Open your imported Horizon spreadsheet in Google Sheets.
 *   2. Go to Extensions -> Apps Script.
 *   3. Paste this entire file into Code.gs and click Save.
 *   4. Reload the spreadsheet, then click Horizon -> Enable Midnight Auto-Reset.
 */

const TASK_SHEET_NAME = "Task Tracker";
const TASK_START_ROW = 13;
const TASK_END_ROW = 47;

const COL_DONE = 2;      // B: DONE
const COL_NAME = 4;      // D: TASK NAME
const COL_STATUS = 7;    // G: STATUS
const COL_CATEGORY = 8;  // H: CATEGORY
const COL_TYPE = 9;      // I: TYPE (Daily Task / Weekly / One-Time)
const COL_PROG = 14;     // N: PROG %
const COL_DONE_DATE = 16;// P: DONE DATE

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Horizon")
    .addItem("Enable Midnight Auto-Reset", "installAutoResetTrigger")
    .addItem("Disable Auto-Reset", "removeAutoResetTriggers")
    .addSeparator()
    .addItem("Reset Daily Tasks Now", "resetDailyTasksNow")
    .addItem("Reset Weekly Tasks Now", "resetWeeklyTasksNow")
    .addToUi();
}

function isCheckedValue_(val) {
  return val === true || val === 1 || val === "1" || val === "x" || val === "X" || val === "✓";
}

function startOfDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function startOfWeekSunday_(d) {
  const s = startOfDay_(d);
  s.setDate(s.getDate() - s.getDay());
  return s;
}

/**
 * Automatically stamps today's date in DONE DATE (col P) when a task is marked done,
 * and clears DONE DATE when unchecked (or Status/Prog% cleared).
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== TASK_SHEET_NAME) return;

  const r1 = e.range.getRow();
  const r2 = r1 + e.range.getNumRows() - 1;
  const c1 = e.range.getColumn();
  const c2 = c1 + e.range.getNumColumns() - 1;

  const touchesTrackedCol =
    (c1 <= COL_DONE && c2 >= COL_DONE) ||
    (c1 <= COL_STATUS && c2 >= COL_STATUS) ||
    (c1 <= COL_PROG && c2 >= COL_PROG);
  if (!touchesTrackedCol) return;

  const fromRow = Math.max(r1, TASK_START_ROW);
  const toRow = Math.min(r2, TASK_END_ROW);
  if (fromRow > toRow) return;

  const today = startOfDay_(new Date());
  for (let r = fromRow; r <= toRow; r++) {
    const taskName = sheet.getRange(r, COL_NAME).getValue();
    if (!taskName) continue;

    const doneVal = sheet.getRange(r, COL_DONE).getValue();
    const statusVal = sheet.getRange(r, COL_STATUS).getValue();
    const progVal = sheet.getRange(r, COL_PROG).getValue();
    const doneDateCell = sheet.getRange(r, COL_DONE_DATE);

    const isDone =
      isCheckedValue_(doneVal) ||
      statusVal === "Complete" ||
      (typeof progVal === "number" && progVal >= 1) ||
      progVal === "100%";

    if (isDone) {
      const curDate = doneDateCell.getValue();
      if (!(curDate instanceof Date) || startOfDay_(curDate).getTime() < today.getTime()) {
        doneDateCell.setValue(today);
      }
    } else if (!doneVal && statusVal !== "Complete") {
      doneDateCell.clearContent();
    }
  }
}

/**
 * Midnight trigger entry point:
 * - Resets Daily Tasks whose DONE DATE is before today (or blank).
 * - Resets Weekly Tasks on Sunday (new week) or when DONE DATE is before this Sunday.
 */
function autoResetRecurringTasks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TASK_SHEET_NAME);
  if (!sheet) return;

  const now = new Date();
  const today = startOfDay_(now);
  const weekStart = startOfWeekSunday_(now);
  const isSunday = now.getDay() === 0;

  resetRows_(sheet, (typeVal, catVal, doneDate) => {
    const isDaily = typeVal === "Daily Task" || catVal === "Daily Task";
    const isWeekly = !isDaily && typeVal === "Weekly";

    if (isDaily) {
      return !(doneDate instanceof Date) || startOfDay_(doneDate).getTime() < today.getTime();
    }
    if (isWeekly) {
      if (doneDate instanceof Date) {
        return startOfDay_(doneDate).getTime() < weekStart.getTime();
      }
      return isSunday;
    }
    return false;
  });
}

function resetDailyTasksNow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TASK_SHEET_NAME);
  if (!sheet) return;
  resetRows_(sheet, (typeVal, catVal) => typeVal === "Daily Task" || catVal === "Daily Task");
}

function resetWeeklyTasksNow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TASK_SHEET_NAME);
  if (!sheet) return;
  resetRows_(sheet, (typeVal, catVal) => typeVal === "Weekly" && catVal !== "Daily Task");
}

function resetRows_(sheet, predicate) {
  const numRows = TASK_END_ROW - TASK_START_ROW + 1;
  const rows = sheet.getRange(TASK_START_ROW, 1, numRows, COL_DONE_DATE).getValues();

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const r = TASK_START_ROW + i;
    const taskName = row[COL_NAME - 1];
    if (!taskName) continue;

    const typeVal = row[COL_TYPE - 1];
    const catVal = row[COL_CATEGORY - 1];
    const doneDate = row[COL_DONE_DATE - 1];

    if (!predicate(typeVal, catVal, doneDate)) continue;

    sheet.getRange(r, COL_DONE).clearContent();
    if (row[COL_STATUS - 1] === "Complete") {
      sheet.getRange(r, COL_STATUS).setValue("New");
    }
    sheet.getRange(r, COL_PROG).clearContent();
    sheet.getRange(r, COL_DONE_DATE).clearContent();
  }
}

function installAutoResetTrigger() {
  removeAutoResetTriggers(true);
  ScriptApp.newTrigger("autoResetRecurringTasks")
    .timeBased()
    .everyDays(1)
    .atHour(0)
    .nearMinute(5)
    .create();
  SpreadsheetApp.getUi().alert("Horizon Auto-Reset enabled: Daily tasks reset at midnight every day, and Weekly tasks reset every Sunday.");
}

function removeAutoResetTriggers(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === "autoResetRecurringTasks") {
      ScriptApp.deleteTrigger(t);
    }
  }
  if (!silent) {
    SpreadsheetApp.getUi().alert("Horizon Auto-Reset disabled.");
  }
}

