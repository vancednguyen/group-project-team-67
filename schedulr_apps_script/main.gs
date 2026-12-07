function onOpen() {
  const subMenu = SpreadsheetApp.getUi()
    .createMenu("Courses")
    .addItem("Pull Semester Schedule", "pull_semester")
    .addItem("Create blank schedule", "create_blank_schedule")
    .addItem("Fill in Responses", "fill_in_responses")
    .addSeparator()
    .addItem("Comparing Room Size (Current Page)", "comparing_rooms_size");

  const changeMenu = SpreadsheetApp.getUi()
    .createMenu("Change Tracking")
    .addItem("View Change Log", "showChangeLog")
    .addItem("View Changed Rows", "showChangedRows")
    .addItem("Jump to Next Change", "jumpToNextChange")
    .addSeparator()
    .addItem("Accept All Changes", "acceptAllChanges")
    .addItem("Undo Changes", "undoAllChanges")
    .addSeparator()
    .addItem("Clear Change Log", "clearChangeLog");

  SpreadsheetApp.getUi()
    .createMenu("Schedulr")
    .addItem("Help / How to use", "showWelcomeGuide")
    .addSeparator()
    .addSubMenu(subMenu)
    .addItem("Build faculty sheet", "buildFacultySheet")
    .addItem("Generate schedule", "generateSchedule")
    // .addItem("Generate course overview", "generateCourseOverview") // dont need for now
    .addSeparator()
    .addSubMenu(changeMenu)
    .addToUi();

  try {
    seedSnapshots();
  } catch (err) {
    console.error(err);
  }
}

/**
 * Finds the form response tab by its headers instead of assuming a specific
 * tab name such as "Form Responses 1".
 */
function getFormResponsesSheet_(ss) {
  const candidates = ss.getSheets().filter((sheet) => {
    const values = sheet.getDataRange().getValues();
    if (!values.length) return false;
    const headers = values[0].map(normalizeRawFormHeader_);
    const hasEmail =
      findRawFormHeader_(headers, ["email", "email_address"]) !== -1;
    const hasCourseChoice = headers.some(
      (header) =>
        header.indexOf("choice_course") !== -1 ||
        header.indexOf("course_preference") !== -1,
    );
    return hasEmail && hasCourseChoice;
  });

  if (!candidates.length) {
    throw new Error(
      "No form response sheet was found. The sheet must contain Email and course-choice columns.",
    );
  }

  const namedCandidate = candidates.find((sheet) =>
    /^form responses?(?: \d+)?$/i.test(sheet.getName().trim()),
  );
  return namedCandidate || candidates[0];
}

function getRawFormColumns_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (!values.length) throw new Error("The form response sheet is empty.");

  const headers = values[0].map(normalizeRawFormHeader_);
  const preferences = [
    findRawFormHeader_(headers, [
      "first_choice_course",
      "course_preference_1",
      "course_1",
    ]),
    findRawFormHeader_(headers, [
      "second_choice_course",
      "course_preference_2",
      "course_2",
    ]),
    findRawFormHeader_(headers, [
      "third_choice_course",
      "course_preference_3",
      "course_3",
    ]),
  ];

  const columns = {
    email: findRawFormHeader_(headers, ["email", "email_address", "e_mail"]),
    preferences: preferences,
    availability: findRawFormHeader_(headers, [
      "availability",
      "available_slots",
      "available_times",
    ]),
    unavailableSlots: findRawFormHeader_(headers, [
      "time_slots_you_cannot_teach",
      "slots_you_cannot_teach",
      "unavailable_slots",
      "blocked_slots",
    ]),
    maxCourses: findRawFormHeader_(headers, [
      "maximum_courses_willing_to_teach",
      "max_courses",
      "maximum_courses",
      "courses_willing_to_teach",
      "max_load",
    ]),
  };

  if (columns.email === -1) {
    throw new Error("The form response sheet is missing an Email column.");
  }
  if (columns.preferences.every((index) => index === -1)) {
    throw new Error(
      "The form response sheet is missing course-choice columns.",
    );
  }
  return columns;
}

function normalizeRawFormHeader_(value) {
  return String(value || "")
    .toLowerCase()
    .replace(/&/g, "and")
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

function findRawFormHeader_(headers, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const alias = normalizeRawFormHeader_(aliases[i]);
    const exactIndex = headers.indexOf(alias);
    if (exactIndex !== -1) return exactIndex;
  }
  return -1;
}

function buildFacultySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = getFormResponsesSheet_(ss);
  const columns = getRawFormColumns_(rawSheet);
  const facultySheet = getOrCreateSheet_(ss, "Faculty");
  const data = rawSheet.getDataRange().getValues();

  facultySheet.clear();
  facultySheet.appendRow(["email", "unavailableSlots", "maxLoad"]);

  if (data.length < 2) {
    styleOutputSheet_(facultySheet);
    return;
  }

  const seen = {};

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    const email = String(row[columns.email] || "")
      .trim()
      .toLowerCase();
    const unavailableSlots = splitMultiSelect_(
      columns.unavailableSlots === -1 ? "" : row[columns.unavailableSlots],
    ).map(normalizeTimeSlot_);
    const maxLoad = Number(
      columns.maxCourses === -1 ? 0 : row[columns.maxCourses] || 0,
    );

    if (!email || seen[email]) continue; // no email, no way to track this professor
    seen[email] = true;

    facultySheet.appendRow([email, unavailableSlots.join(", "), maxLoad]);
  }

  styleOutputSheet_(facultySheet);
}

// Fills the "Generated Schedule" sheet (instructor, days, time, Notes) from the
// form responses. Same engine as Courses > Fill in Responses, without the picker.
function generateSchedule() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(GENERATED_SCHEDULE_SHEET)) {
    SpreadsheetApp.getUi().alert(
      'No "' +
        GENERATED_SCHEDULE_SHEET +
        '" sheet found. Run Courses > Create blank schedule first.',
    );
    return;
  }
  const rawSheet = getFormResponsesSheet_(ss);
  SpreadsheetApp.getUi().alert(
    runFill(rawSheet.getName(), GENERATED_SCHEDULE_SHEET),
  );
}

const NO_RANK = 9999; // blank/invalid Rank sorts after every ranked staff member

// { email: rank } from the Rank column; blank/invalid = unranked; lowest rank wins if an email repeats

// [{ facultyId, courseCode, preferenceRank, preferredTime }] from the 1st/2nd/3rd choice columns

function splitMultiSelect_(value) {
  return String(value || "")
    .split(",")
    .map((x) => String(x).trim())
    .filter(Boolean)
    .filter(
      (x) => x.toLowerCase() !== "none" && x.toLowerCase() !== "no preference",
    );
}

function normalizeCourseCode_(value) {
  const text = String(value || "")
    .toUpperCase()
    .replace(/\s+/g, " ")
    .trim();

  const match = text.match(/^([A-Z]{2,4}\s*\d+[A-Z]?)/);
  return match ? match[1].replace(/\s+/g, " ").trim() : text;
}

function normalizeTimeSlot_(value) {
  return String(value || "")
    .replace(/\s+/g, " ")
    .trim();
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleOutputSheet_(sheet) {
  reseedSheet_(sheet);
  if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) return;
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight("bold");
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, sheet.getLastColumn());
}

const CHANGE_LOG_SHEET_NAME = "Change_Log";
const CHANGED_ROWS_SHEET_NAME = "Changed_Rows";
const CHANGE_HIGHLIGHT_COLOR = "#F4CCCC";
const CHANGE_LOG_DATE_HEADER_COLOR = "#FFF2CC";
const CHANGE_EXCLUDED_SHEETS = [CHANGE_LOG_SHEET_NAME, CHANGED_ROWS_SHEET_NAME];

function recordChange_(sheet, cell, oldValue, newValue, isBulk) {
  const a1 = cell.getA1Notation();
  const id = sheet.getName() + "!" + a1;
  const user = getEditingUser_();
  const now = new Date();
  const timestamp = Utilities.formatDate(
    now,
    Session.getScriptTimeZone(),
    "MM/dd/yyyy HH:mm",
  );

  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};
  const existing = map[id];
  const isRevert = !!(
    existing &&
    existing.hasOriginal &&
    normalizeValue_(existing.originalValue) === normalizeValue_(newValue)
  );

  const previousText = isBulk
    ? "(bulk edit - previous value not captured)"
    : formatValueForNote_(oldValue);
  const newText = formatValueForNote_(newValue);

  const entryText =
    previousText +
    " -> " +
    newText +
    "\nChanged by: " +
    user +
    "\nChanged at: " +
    timestamp;

  cell.setBackground(isRevert ? null : CHANGE_HIGHLIGHT_COLOR);

  logChange_(sheet.getName(), a1, previousText, newText, user, now);
  addPendingChange_(sheet.getName(), a1, oldValue, isBulk, entryText, isRevert);
  refreshCellNote_(sheet, a1);
  refreshChangedRowsSheet_();
}

function getEditingUser_() {
  try {
    const email = Session.getActiveUser().getEmail();
    return email || "Unknown user";
  } catch (err) {
    return "Unknown user";
  }
}

function normalizeValue_(value) {
  if (value === null || value === undefined) return "";
  const text = String(value).trim();
  if (/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(text)) {
    return String(Number(text));
  }
  return text;
}

function formatValueForNote_(value) {
  const text = normalizeValue_(value);
  return text === "" ? "(empty)" : text;
}

function logChange_(sheetName, a1, previousValue, newValue, user, timestamp) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = getOrCreateChangeLogSheet_(ss);
  const dayStart = new Date(
    timestamp.getFullYear(),
    timestamp.getMonth(),
    timestamp.getDate(),
  );

  const hasExistingRows = logSheet.getLastRow() >= 2;
  const topRowIsToday =
    hasExistingRows && isSameDay_(logSheet.getRange(2, 1).getValue(), dayStart);

  if (!topRowIsToday) {
    // Insert a date-header row right under the column headers if new day, above whatever day was previously on top.
    logSheet.insertRowBefore(2);
    const headerRange = logSheet.getRange(2, 1, 1, 7);
    headerRange.setBackground(CHANGE_LOG_DATE_HEADER_COLOR);
    logSheet.getRange(2, 1).setValue(dayStart).setNumberFormat("M/d/yyyy");
  }

  // New entry always goes right under that day's header, so entries for the same day stack below their date row without touching earlier days.
  // insertRowBefore copies the background of the adjacent row, so the new row picks up the date header's highlight - clear it explicitly.
  // Column 7 (description) is left blank here — it's a manual field, only filled in if the user types into it directly.
  logSheet.insertRowBefore(3);
  logSheet.getRange(3, 1, 1, 7).setBackground(null);
  logSheet
    .getRange(3, 1, 1, 6)
    .setValues([[timestamp, user, sheetName, a1, previousValue, newValue]]);
}

function isSameDay_(a, b) {
  if (!(a instanceof Date) || !(b instanceof Date)) return false;
  return (
    a.getFullYear() === b.getFullYear() &&
    a.getMonth() === b.getMonth() &&
    a.getDate() === b.getDate()
  );
}

function getOrCreateChangeLogSheet_(ss) {
  let sheet = ss.getSheetByName(CHANGE_LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CHANGE_LOG_SHEET_NAME);
    sheet.appendRow([
      "timestamp",
      "user",
      "sheet",
      "cell",
      "previousValue",
      "newValue",
      "description",
    ]);
    styleOutputSheet_(sheet);
    sheet.hideSheet();
  }
  return sheet;
}

function getOrCreateChangedRowsSheet_(ss) {
  let sheet = ss.getSheetByName(CHANGED_ROWS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CHANGED_ROWS_SHEET_NAME);
    sheet.hideSheet();
  }
  return sheet;
}

function refreshChangedRowsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};

  // Group changed cells by sheet + row so each row is only pulled once.
  const rowsBySheet = {};
  Object.keys(map).forEach((id) => {
    const parts = id.split("!");
    const sheetName = parts[0];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    const row = sheet.getRange(parts[1]).getRow();
    if (!rowsBySheet[sheetName]) rowsBySheet[sheetName] = [];
    if (rowsBySheet[sheetName].indexOf(row) === -1)
      rowsBySheet[sheetName].push(row);
  });

  const out = getOrCreateChangedRowsSheet_(ss);
  out.clear();

  let outRow = 1;
  Object.keys(rowsBySheet).forEach((sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    const lastCol = sheet ? sheet.getLastColumn() : 0;
    if (!sheet || !lastCol) return;

    out.getRange(outRow, 1).setValue(sheetName).setFontWeight("bold");
    outRow++;
    out
      .getRange(outRow, 1, 1, lastCol)
      .setValues(sheet.getRange(1, 1, 1, lastCol).getValues());
    outRow++;

    rowsBySheet[sheetName]
      .sort((a, b) => a - b)
      .forEach((row) => {
        out
          .getRange(outRow, 1, 1, lastCol)
          .setValues(sheet.getRange(row, 1, 1, lastCol).getValues());
        outRow++;
      });
    outRow++;
  });
}

function addPendingChange_(
  sheetName,
  a1,
  rawOldValue,
  isBulk,
  entryText,
  isReverted,
) {
  const props = PropertiesService.getDocumentProperties();
  const key = "pendingChanges";
  const raw = props.getProperty(key);
  const map = raw ? JSON.parse(raw) : {};
  const id = sheetName + "!" + a1;

  if (!map[id]) {
    map[id] = {
      history: [],
      originalValue: isBulk
        ? null
        : rawOldValue === undefined
          ? ""
          : rawOldValue,
      hasOriginal: !isBulk,
    };
  }

  map[id].reverted = !!isReverted;

  map[id].history.push({
    previousValue: isBulk ? null : rawOldValue,
    isBulk: !!isBulk,
    noteText: entryText,
  });

  props.setProperty(key, JSON.stringify(map));
}

function refreshCellNote_(sheet, a1) {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};
  const id = sheet.getName() + "!" + a1;
  const entry = map[id];
  const range = sheet.getRange(a1);

  if (!entry || !entry.history || !entry.history.length) {
    range.clearNote();
    return;
  }

  range.setNote(entry.history.map((h) => h.noteText).join("\n\n"));
}

function jumpToNextChange() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};
  const ids = Object.keys(map);

  if (!ids.length) {
    SpreadsheetApp.getUi().alert("No tracked changes found.");
    return;
  }

  let idx = Number(props.getProperty("pendingChangeIndex") || 0);
  if (idx >= ids.length) idx = 0;

  const parts = ids[idx].split("!");
  const sheetName = parts[0];
  const a1 = parts[1];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    ss.setActiveSheet(sheet);
    sheet.getRange(a1).activate();
  }

  props.setProperty("pendingChangeIndex", String(idx + 1));
}

function acceptAllChanges() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    "Accept all tracked changes?",
    "This confirms the current values are correct and removes the highlight colors and notes from tracked cells. The values themselves are kept as-is, nothing is reverted.",
    ui.ButtonSet.YES_NO,
  );
  if (resp !== ui.Button.YES) return;

  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};
  const ids = Object.keys(map);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ids.forEach((id) => {
    const parts = id.split("!");
    const sheetName = parts[0];
    const a1 = parts[1];
    const sheet = ss.getSheetByName(sheetName);
    if (sheet) {
      const range = sheet.getRange(a1);
      range.setBackground(null);
      range.clearNote();
    }
  });

  try {
    refreshScheduleNotes_(ss, ids);
  } catch (err) {
    console.error(err);
  }

  props.deleteProperty("pendingChanges");
  props.deleteProperty("pendingChangeIndex");
  refreshChangedRowsSheet_();
  ui.alert("Accepted " + ids.length + " change(s).");
}

function undoAllChanges() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    "Undo tracked changes?",
    "This steps each tracked cell back by one edit (its most recent change) and updates the note to show whatever history is left. The cell stays highlighted as long as history remains; once it's undone all the way back to its original value, the highlight clears automatically. Cells changed by a bulk edit (paste/fill) don't have a captured previous value, so that edit is dropped from the note without changing the cell's value.",
    ui.ButtonSet.YES_NO,
  );
  if (resp !== ui.Button.YES) return;

  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  const map = raw ? JSON.parse(raw) : {};
  const ids = Object.keys(map);
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let undone = 0;
  let skipped = 0;

  ids.forEach((id) => {
    const parts = id.split("!");
    const sheetName = parts[0];
    const a1 = parts[1];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const entry = map[id];
    const history = (entry && entry.history) || [];
    if (!history.length) return; // already fully undone, stays highlighted

    const last = history.pop();
    const range = sheet.getRange(a1);

    if (last.isBulk) {
      skipped++;
    } else {
      range.setValue(last.previousValue);
      syncSnapshotRange_(sheet, range);
      undone++;
    }

    if (history.length) {
      range.setNote(history.map((h) => h.noteText).join("\n\n"));
      // Still has history left, stays highlighted.
    } else {
      range.clearNote();
      range.setBackground(null);
      delete map[id];
    }
  });

  props.setProperty("pendingChanges", JSON.stringify(map));

  refreshChangedRowsSheet_();

  ui.alert(
    "Undid " +
      undone +
      " cell(s)." +
      (skipped > 0
        ? " " +
          skipped +
          " bulk-edit entr" +
          (skipped === 1 ? "y" : "ies") +
          " couldn't be undone and " +
          (skipped === 1 ? "was" : "were") +
          " just dropped from the note."
        : ""),
  );
}

function clearChangeLog() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    "Clear the Change Log?",
    "This deletes every row in the Change_Log sheet. It does not affect the highlight colors or notes on tracked cells.",
    ui.ButtonSet.YES_NO,
  );
  if (resp !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = getOrCreateChangeLogSheet_(ss);
  const lastRow = logSheet.getLastRow();
  if (lastRow > 1) {
    logSheet.deleteRows(2, lastRow - 1);
  }

  ui.alert("Change Log cleared.");
}

function showChangeLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateChangeLogSheet_(ss);
  sheet.showSheet();
  ss.setActiveSheet(sheet);
}

function showChangedRows() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateChangedRowsSheet_(ss);
  sheet.showSheet();
  ss.setActiveSheet(sheet);
}
