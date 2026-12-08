// Single source of truth for the Help dialog and the Readme sheet.
// Edit HELP_SECTIONS below and both stay in sync.

const README_SHEET_NAME = "Readme";
const SHEET_COPY_URL =
  "https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/copy";
const FORM_COPY_URL =
  "https://docs.google.com/forms/d/1c1-GnMwr-utMf0g2aXyGNXCMN-2I2RFzwJoN2Vh1Mh8/copy";
const APPS_SCRIPT_SETTINGS_URL = "https://script.google.com/home/usersettings";

const HELP_SECTIONS = [
  {
    title: "One-time setup",
    items: [
      { text: "Make a copy of the Schedulr sheet.", url: SHEET_COPY_URL },
      { text: "Make a copy of the Schedulr form.", url: FORM_COPY_URL },
      {
        text: "Turn on the Google Apps Script API.",
        url: APPS_SCRIPT_SETTINGS_URL,
      },
      {
        text: "In the form, open Responses > Link to Sheets and link it to your copy of the sheet. The scripts find the response tab by its column headers, so it does not need to be named Form Responses 1. If a new tab is not picked up, delete the old response tabs.",
      },
      {
        text: "In the sheet, open Extensions > Apps Script and run authorizeSchedulr and installStructureTrigger once each.",
      },
      {
        text: "Make sure the Rooms sheet has Room and Student Seats columns.",
      },
    ],
  },
  {
    title: "Build a schedule (run in this order)",
    items: [
      {
        text: "Courses > Pull Semester Schedule: choose the source, semester and year, then type or pick a course group (such as CMPE) and click Pull. Undergraduate sections only. This creates a Pull_ sheet.",
      },
      {
        text: "Courses > Create blank schedule: choose a Pull_ sheet. This creates the Generated Schedule sheet with days, time and instructor cleared and Open Seats set to each room's capacity from the Rooms sheet.",
      },
      {
        text: "On the form responses sheet, type each staff member's Rank (1 = highest priority, blank = last). Rank decides who is placed first.",
      },
      {
        text: "Schedulr > Build faculty sheet (optional summary): creates a Faculty sheet with each professor's email, unavailable slots and max course load.",
      },
      {
        text: "Schedulr > Generate schedule: fills instructor, days, time and Notes on Generated Schedule. Each professor is placed only in slots inside their availability, outside their cannot-teach slots, within their max load, and never in overlapping slots. Courses > Fill in Responses does the same but lets you choose which response and schedule sheets to use.",
      },
      {
        text: "Read the Notes column to see which choice each professor got, whether the day and time fit their availability, and their rank.",
      },
    ],
  },
  {
    title: "Room swaps",
    items: [
      {
        text: "Open a schedule sheet (columns Course, Section, Days, Times, Location, Open Seats) and run Courses > Comparing Room Size (Current Page). It lists sections with 0 open seats that could trade rooms with a section at the same days and time that has more than 2 open seats and a room at least as large. Results are saved in the Room_Swap_Options sheet.",
      },
    ],
  },
  {
    title: "Change tracking",
    items: [
      {
        text: "Manual edits are highlighted in red, and the cell note shows its edit history.",
      },
      {
        text: "Schedulr > View Change Log: every edit, grouped by day with the newest first.",
      },
      {
        text: "Schedulr > View Changed Rows: the full row for every row with a tracked change.",
      },
      {
        text: "Schedulr > Jump to Next Change: moves to the next highlighted cell.",
      },
      {
        text: "Schedulr > Undo Changes: steps each highlighted cell back by one edit. The highlight clears once a cell is back to its original value.",
      },
      {
        text: "Schedulr > Accept All Changes: keeps the current values and removes the highlights and notes.",
      },
      {
        text: "Schedulr > Clear Change Log: deletes the Change_Log rows. It does not touch highlights or notes.",
      },
    ],
  },
];

function showWelcomeIfNeeded() {
  const properties = PropertiesService.getUserProperties();

  if (properties.getProperty("welcomeShown") === "true") return;

  showWelcomeGuide();

  properties.setProperty("welcomeShown", "true");
}

function helpEscape_(value) {
  return String(value === undefined || value === null ? "" : value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function showWelcomeGuide() {
  const body = HELP_SECTIONS.map((section) => {
    const items = section.items
      .map((item) => {
        const text = helpEscape_(item.text);
        return (
          "<li>" +
          (item.url
            ? "<a href='" +
              helpEscape_(item.url) +
              "' target='_blank'>" +
              text +
              "</a>"
            : text) +
          "</li>"
        );
      })
      .join("");
    return "<h3>" + helpEscape_(section.title) + "</h3><ol>" + items + "</ol>";
  }).join("");

  const html = HtmlService.createHtmlOutput(
    "<html><head><base target='_top'><style>" +
      "body{font-family:Arial,sans-serif;padding:20px;color:#202124;font-size:13px}" +
      "h2{margin-top:0}h3{margin-bottom:4px}li{margin-bottom:6px}" +
      "button{margin:14px 8px 0 0;padding:8px 16px;border:0;border-radius:4px;cursor:pointer;background:#1a73e8;color:white}" +
      "button.secondary{background:#e8eaed;color:#202124}" +
      "</style></head><body>" +
      "<h2>How to use Schedulr</h2>" +
      body +
      '<button onclick="google.script.run.withSuccessHandler(function(){google.script.host.close();}).openReadme();">Open Readme sheet</button>' +
      "<button class='secondary' onclick='google.script.host.close()'>Close</button>" +
      "</body></html>",
  )
    .setWidth(700)
    .setHeight(600);

  SpreadsheetApp.getUi().showModalDialog(html, "Schedulr Help");
}

function findReadmeSheet_(ss) {
  return (
    ss
      .getSheets()
      .find(
        (s) => s.getName().toLowerCase() === README_SHEET_NAME.toLowerCase(),
      ) || null
  );
}

// Opens the Readme sheet, creating it if it does not exist yet.
function openReadme() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = findReadmeSheet_(ss);
  if (!sheet) {
    sheet = ss.insertSheet(README_SHEET_NAME);
    writeReadmeSheet_(sheet);
  }
  ss.setActiveSheet(sheet);
}

// Overwrites the Readme sheet with the current HELP_SECTIONS.
// Run once from the Apps Script editor (or add it to the menu) after updating the text.
function rebuildReadme() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = findReadmeSheet_(ss) || ss.insertSheet(README_SHEET_NAME);
  writeReadmeSheet_(sheet);
  ss.setActiveSheet(sheet);
}

function writeReadmeSheet_(sheet) {
  sheet.clear();

  const rows = [["Schedulr User Guide", ""]];
  const links = []; // [row, url]
  const sectionRows = [];

  HELP_SECTIONS.forEach((section) => {
    rows.push(["", ""]);
    rows.push([section.title, ""]);
    sectionRows.push(rows.length);
    section.items.forEach((item, i) => {
      rows.push([i + 1, item.text]);
      if (item.url) links.push([rows.length, item.url, item.text]);
    });
  });

  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.getRange(1, 1).setFontWeight("bold").setFontSize(14);
  sectionRows.forEach((r) => sheet.getRange(r, 1).setFontWeight("bold"));

  links.forEach((l) => {
    sheet
      .getRange(l[0], 2)
      .setRichTextValue(
        SpreadsheetApp.newRichTextValue()
          .setText(l[2])
          .setLinkUrl(l[1])
          .build(),
      );
  });

  sheet.getRange(1, 1, rows.length, 1).setVerticalAlignment("top");
  sheet.getRange(1, 1, rows.length, 2).setVerticalAlignment("top");
  sheet.getRange(1, 2, rows.length, 1).setWrap(true);
  sheet.getRange(1, 1, rows.length, 1).setHorizontalAlignment("left");
  sheet.setColumnWidth(1, 260);
  sheet.setColumnWidth(2, 700);
}

function resetWelcomeGuide() {
  PropertiesService.getUserProperties().deleteProperty("welcomeShown");
  SpreadsheetApp.getUi().alert(
    "The welcome guide will appear the next time you open the spreadsheet.",
  );
}

function setupWelcomeTrigger() {
  const triggers = ScriptApp.getProjectTriggers();

  const alreadyExists = triggers.some(
    (trigger) => trigger.getHandlerFunction() === "showWelcomeOnOpen",
  );

  if (!alreadyExists) {
    ScriptApp.newTrigger("showWelcomeOnOpen")
      .forSpreadsheet(SpreadsheetApp.getActive())
      .onOpen()
      .create();
  }

  SpreadsheetApp.getUi().alert("Welcome trigger has been installed.");
}

function showWelcomeOnOpen() {
  showWelcomeGuide();
}
