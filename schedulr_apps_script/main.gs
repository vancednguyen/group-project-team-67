const subMenu = SpreadsheetApp.getUi()
  .createMenu("Courses")
  .addItem("Pull Semester Schedule", "pull_semester")
  .addItem("Create blank schedule", "create_blank_schedule")
  .addItem("Fill in Responses", "fill_in_responses")
  .addSeparator()
  .addItem("Comparing Room Size (Current Page)", "comparing_room_size");
//.addItem("reset welcome", "resetWelcomeGuide")
//.addItem("Update Courses", "update_courses")

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Schedulr")
    .addItem("Build faculty sheet", "buildFacultySheet")
    .addItem("Generate schedule", "generateSchedule")
    .addSubMenu(subMenu)
    .addSeparator()
    .addItem("Help / How to use", "showWelcomeGuide")
    // .addItem("Generate course overview", "generateCourseOverview") // dont need for now
    .addSeparator()
    .addItem("View Change Log", "showChangeLog")
    .addItem("View Changed Rows", "showChangedRows")
    .addItem("Clear Change Log", "clearChangeLog")
    .addItem("Jump to Next Change", "jumpToNextChange")
    .addItem("Accept All Changes", "acceptAllChanges")
    .addItem("Undo Changes", "undoAllChanges")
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

function generateSchedule() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const coursesSheet = mustGetSheet_(ss, "Courses");
  const rawSheet = getFormResponsesSheet_(ss);
  // Auto-build missing/empty Faculty sheet
  const facultySheet = ensureFacultySheetReady_(ss, rawSheet);

  const courses = getNormalizedCourses_(coursesSheet);
  const faculty = getNormalizedFaculty_(facultySheet);
  const timeSlots = getNormalizedTimeSlots_();

  // Rank (admin-entered, 1 = highest priority) and course choices are read live from the form responses sheet
  const ranks = getFormRanks_(rawSheet);
  faculty.forEach((f) => {
    f.rank = ranks[f.facultyId] || NO_RANK;
  });
  const preferences = getFormPreferences_(rawSheet);

  if (!courses.length) throw new Error("Courses sheet has no usable rows.");
  if (!faculty.length) throw new Error("Faculty sheet has no usable rows.");
  if (!timeSlots.length) throw new Error("No usable time slots found.");

  const scheduleRows = [];
  const facultyLoad = {};
  const facultyAssignments = {};

  faculty.forEach((f) => {
    facultyLoad[f.facultyId] = 0;
    facultyAssignments[f.facultyId] = [];
  });

  const expandedCourses = expandCourses_(courses).sort((a, b) =>
    compareExpandedCourses_(a, b, preferences),
  );

  expandedCourses.forEach((course) => {
    const allowedTerms = course.termsOffered.length
      ? course.termsOffered
      : ["Spring"];
    let bestChoice = null;

    for (const term of allowedTerms) {
      for (const slot of timeSlots) {
        if (
          course.allowedTimeSlots.length &&
          course.allowedTimeSlots.indexOf(slot) === -1
        ) {
          continue;
        }

        const candidates = faculty
          .filter((f) => !isUnavailableForSlot_(f, slot))
          .filter((f) => !hasTimeConflict_(f, term, slot, facultyAssignments))
          .filter((f) => !isOverloaded_(f, facultyLoad))
          .sort((a, b) =>
            compareCandidatesForSlot_(
              a,
              b,
              course,
              term,
              slot,
              preferences,
              facultyLoad,
            ),
          );

        if (candidates.length) {
          const picked = candidates[0];
          const score = scoreCandidateChoice_(
            picked,
            course,
            term,
            slot,
            preferences,
            facultyLoad,
          );

          if (!bestChoice || score < bestChoice.score) {
            bestChoice = {
              score: score,
              faculty: picked,
              term: term,
              timeSlot: slot,
            };
          }
        }
      }
    }

    if (bestChoice) {
      const picked = bestChoice.faculty;
      facultyLoad[picked.facultyId] += 1;
      facultyAssignments[picked.facultyId].push({
        term: bestChoice.term,
        timeSlot: bestChoice.timeSlot,
        courseCode: course.courseCode,
        section: course.section,
      });

      scheduleRows.push([
        bestChoice.term,
        course.courseCode,
        course.courseName,
        course.section,
        picked.facultyId,
        bestChoice.timeSlot,
        "ASSIGNED",
        buildAssignmentNote_(
          picked.facultyId,
          course.courseCode,
          bestChoice.timeSlot,
          preferences,
          picked.rank,
        ),
      ]);
    }
  });

  writeSheet_(
    ss,
    "ScheduleOutput",
    [
      "term",
      "courseCode",
      "courseName",
      "section",
      "email",
      "timeSlot",
      "status",
      "notes",
    ],
    scheduleRows,
  );
}

const NO_RANK = 9999; // blank/invalid Rank sorts after every ranked staff member

// { email: rank } from the Rank column; blank/invalid = unranked; lowest rank wins if an email repeats
function getFormRanks_(rawSheet) {
  const values = rawSheet.getDataRange().getValues();
  const headers = values[0].map(normalizeRawFormHeader_);
  const emailCol = findRawFormHeader_(headers, [
    "email",
    "email_address",
    "e_mail",
  ]);
  const rankCol = findRawFormHeader_(headers, ["rank"]);
  const ranks = {};
  if (emailCol === -1 || rankCol === -1) return ranks;

  values.slice(1).forEach((row) => {
    const email = String(row[emailCol] || "")
      .trim()
      .toLowerCase();
    const rank = parseInt(row[rankCol], 10);
    if (!email || !(rank >= 1)) return;
    ranks[email] = Math.min(ranks[email] || NO_RANK, rank);
  });
  return ranks;
}

// [{ facultyId, courseCode, preferenceRank, preferredTime }] from the 1st/2nd/3rd choice columns
function getFormPreferences_(rawSheet) {
  const columns = getRawFormColumns_(rawSheet);
  const values = rawSheet.getDataRange().getValues();
  const seen = {};
  const prefs = [];

  values.slice(1).forEach((row) => {
    const email = String(row[columns.email] || "")
      .trim()
      .toLowerCase();
    if (!email) return;
    columns.preferences.forEach((col, i) => {
      if (col === -1) return;
      const code = normalizeCourseCode_(row[col]);
      const key = email + "|" + code;
      if (!code || seen[key]) return;
      seen[key] = true;
      prefs.push({
        facultyId: email,
        courseCode: code,
        preferenceRank: i + 1,
        preferredTime: "",
      });
    });
  });
  return prefs;
}

function getNormalizedCourses_(sheet) {
  const rows = sheetToObjects_(sheet);
  return rows
    .map((r) => ({
      courseCode: normalizeCourseCode_(
        pickField_(r, ["courseCode", "CourseCode", "course", "Course"]),
      ),
      courseName:
        pickField_(r, [
          "courseName",
          "CourseName",
          "course_title",
          "Course_Title",
          "title",
          "Title",
        ]) || "",
      sectionsNeeded: Number(
        pickField_(r, [
          "sectionsNeeded",
          "SectionsNeeded",
          "section_amount",
          "sectionAmount",
          "sections",
        ]) || 1,
      ),
      termsOffered: splitList_(
        pickField_(r, [
          "termsOffered",
          "TermsOffered",
          "term",
          "Term",
          "terms",
        ]),
      ),
      allowedTimeSlots: splitList_(
        pickField_(r, [
          "valid_class_times",
          "allowedTimeSlots",
          "AllowedTimeSlots",
          "allowedSlots",
          "AllowedSlots",
        ]),
      ).map(normalizeTimeSlot_),
      category: String(pickField_(r, ["category", "Category"]) || "").trim(),
    }))
    .map((r) => {
      // These courses have multiple sections at the same time but are taught at the same time by one professor
      const singleSectionCourses = ["CMPE 195A", "CMPE 195B"];
      if (singleSectionCourses.includes(r.courseCode)) {
        r.sectionsNeeded = 1;
      }
      return r;
    })
    .filter((r) => r.courseCode && Number(r.sectionsNeeded || 0) > 0);
}

function getNormalizedFaculty_(sheet) {
  const rows = sheetToObjects_(sheet);

  return rows
    .map((r) => {
      const email = String(pickField_(r, ["email", "Email"]) || "")
        .trim()
        .toLowerCase();
      return {
        facultyId: email,
        email: email,
        unavailableSlots: splitList_(
          pickField_(r, [
            "unavailableSlots",
            "UnavailableSlots",
            "blockedSlots",
            "BlockedSlots",
          ]),
        ).map(normalizeTimeSlot_),
        maxLoad: Number(
          pickField_(r, ["maxLoad", "MaxLoad", "maxCourses", "Max Courses"]) ||
            0,
        ),
      };
    })
    .filter((r) => r.facultyId);
}

function getNormalizedTimeSlots_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const coursesSheet = ss.getSheetByName("Courses");
  if (!coursesSheet) return [];

  const rows = sheetToObjects_(coursesSheet);
  const slots = [];

  rows.forEach((r) => {
    const times = String(
      pickField_(r, ["valid_class_times", "allowedTimeSlots"]) || "",
    ).trim();
    if (!times) return;
    times
      .split(",")
      .map((t) => t.trim())
      .filter(Boolean)
      .forEach((t) => {
        if (!slots.includes(t)) slots.push(t);
      });
  });

  return slots;
}

function compareExpandedCourses_(a, b, preferences) {
  const aPref = countPreferenceMatches_(a.courseCode, preferences);
  const bPref = countPreferenceMatches_(b.courseCode, preferences);
  if (aPref !== bPref) return aPref - bPref;

  return a.courseCode.localeCompare(b.courseCode);
}

function compareCandidatesForSlot_(
  a,
  b,
  course,
  term,
  slot,
  preferences,
  facultyLoad,
) {
  return (
    scoreCandidateChoice_(a, course, term, slot, preferences, facultyLoad) -
    scoreCandidateChoice_(b, course, term, slot, preferences, facultyLoad)
  );
}

function scoreCandidateChoice_(
  faculty,
  course,
  term,
  slot,
  preferences,
  facultyLoad,
) {
  const prefScore = getPreferenceScore_(
    faculty.facultyId,
    course.courseCode,
    preferences,
  );
  const timeScore = getPreferredTimeScore_(
    faculty.facultyId,
    slot,
    preferences,
  );
  const loadScore = Number(facultyLoad[faculty.facultyId] || 0);

  const rankScore = Math.min(Number(faculty.rank) || NO_RANK, NO_RANK);

  // course preference first, then staff rank (lower number wins ties), then time, then load
  return prefScore * 1000000 + rankScore * 100 + timeScore * 10 + loadScore;
}

function buildAssignmentNote_(
  facultyId,
  courseCode,
  timeSlot,
  preferences,
  rank,
) {
  const courseRank = getPreferenceScore_(facultyId, courseCode, preferences);
  const timeRank = getPreferredTimeScore_(facultyId, timeSlot, preferences);

  const notes = [];
  if (courseRank < 999) notes.push("course preference rank " + courseRank);
  else notes.push("no stated preference for this course");

  if (timeRank === 0) notes.push("preferred time matched");
  else notes.push("standard slot assigned");

  notes.push(rank && rank < NO_RANK ? "staff rank " + rank : "no staff rank");

  return notes.join("; ");
}

function countPreferenceMatches_(courseCode, preferences) {
  return preferences.filter(
    (p) =>
      normalizeCourseCode_(p.courseCode) === normalizeCourseCode_(courseCode),
  ).length;
}

function getPreferenceScore_(facultyId, courseCode, preferences) {
  const row = preferences.find(
    (p) =>
      String(p.facultyId).trim() === String(facultyId).trim() &&
      normalizeCourseCode_(p.courseCode) === normalizeCourseCode_(courseCode),
  );
  return row ? Number(row.preferenceRank || 999) : 999;
}

function getPreferredTimeScore_(facultyId, timeSlot, preferences) {
  const rows = preferences.filter(
    (p) => String(p.facultyId).trim() === String(facultyId).trim(),
  );
  if (!rows.length) return 1;
  const match = rows.find(
    (r) =>
      String(r.preferredTime).trim() &&
      normalizeTimeSlot_(r.preferredTime) === normalizeTimeSlot_(timeSlot),
  );
  return match ? 0 : 1;
}

function isUnavailableForSlot_(faculty, timeSlot) {
  if (!timeSlot) return false;
  return faculty.unavailableSlots.includes(normalizeTimeSlot_(timeSlot));
}

function isOverloaded_(faculty, facultyLoad) {
  const max = Number(faculty.maxLoad || 0);
  if (max <= 0) return false;
  return (facultyLoad[faculty.facultyId] || 0) >= max;
}

function hasTimeConflict_(faculty, term, timeSlot, facultyAssignments) {
  if (!timeSlot) return false;
  const assignments = facultyAssignments[faculty.facultyId] || [];
  return assignments.some(
    (a) =>
      String(a.term).trim() === String(term).trim() &&
      normalizeTimeSlot_(a.timeSlot) === normalizeTimeSlot_(timeSlot),
  );
}

function expandCourses_(courses) {
  const expanded = [];
  courses.forEach((course) => {
    const count = Number(course.sectionsNeeded || 1);
    for (let i = 1; i <= count; i++) {
      expanded.push({
        courseCode: course.courseCode,
        courseName: course.courseName,
        termsOffered: course.termsOffered,
        allowedTimeSlots: course.allowedTimeSlots,
        category: course.category,
        section: i,
      });
    }
  });
  return expanded;
}

function ensureFacultySheetReady_(ss, rawSheet) {
  let sheet = ss.getSheetByName("Faculty");
  if (!sheet || sheet.getLastRow() < 2) {
    buildFacultySheet();
    sheet = ss.getSheetByName("Faculty");
  }
  return sheet;
}

function sheetToObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (!values.length) return [];
  const headers = values.shift().map((h) => String(h).trim());
  return values
    .filter((row) => row.some((cell) => String(cell).trim() !== ""))
    .map((row) => {
      const obj = {};
      headers.forEach((header, index) => (obj[header] = row[index]));
      return obj;
    });
}

function writeSheet_(ss, name, headers, rows) {
  const sheet = getOrCreateSheet_(ss, name);
  clearTrackedChangesForSheet_(ss, name);
  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
  styleOutputSheet_(sheet);
}

function writeSingleColumnBlock_(sheet, startRow, col, rows) {
  if (rows.length) {
    sheet.getRange(startRow, col, rows.length, 1).setValues(rows);
  }
}

function pickField_(obj, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    if (Object.prototype.hasOwnProperty.call(obj, aliases[i]))
      return obj[aliases[i]];
  }
  return "";
}

function splitList_(value) {
  return String(value || "")
    .split(",")
    .map((x) => String(x).trim())
    .filter(Boolean);
}

function splitMultiSelect_(value) {
  return String(value || "")
    .split(",")
    .map((x) => String(x).trim())
    .filter(Boolean)
    .filter(
      (x) => x.toLowerCase() !== "none" && x.toLowerCase() !== "no preference",
    );
}

function uniqueList_(arr) {
  const seen = {};
  const out = [];
  arr.forEach((item) => {
    const key = String(item);
    if (!seen[key]) {
      seen[key] = true;
      out.push(item);
    }
  });
  return out;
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

function normalizeBoolean_(value) {
  const v = String(value || "")
    .trim()
    .toUpperCase();
  return v === "TRUE" || v === "YES" || v === "Y" || v === "1";
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function mustGetSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error("Missing sheet: " + name);
  return sheet;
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

function clearTrackedChangesForSheet_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() > 0 && dataRange.getNumColumns() > 0) {
      dataRange.setBackground(null);
      dataRange.clearNote();
    }
  }

  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty("pendingChanges");
  if (!raw) return;
  const map = JSON.parse(raw);
  const filtered = {};
  Object.keys(map).forEach((id) => {
    if (id.split("!")[0] !== sheetName) filtered[id] = map[id];
  });
  props.setProperty("pendingChanges", JSON.stringify(filtered));
  refreshChangedRowsSheet_();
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
