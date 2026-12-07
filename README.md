# Schedulr

> A constraint-based faculty scheduling tool that automatically assigns professors to courses and generates time slots based on preferences and availability.

## Team

| Name   | GitHub                                           | Email                      |
| ------ | ------------------------------------------------ | -------------------------- |
| Nick   | [@nick-mama](https://github.com/nick-mama)       | nickjason.mamaoag@sjsu.edu |
| Vance  | [@vancednguyen](https://github.com/vancednguyen) | vance.nguyen@sjsu.edu      |
| Yashas | [@YashSat21](https://github.com/YashSat21)       | yashas.satheesh@sjsu.edu   |

**Advisor:** Professor Rojas

---

## Project Description

Departments plan CMPE and SE course offerings in manual spreadsheets, which makes it hard to balance faculty preferences, availability, and workload without creating conflicts. Schedulr runs inside Google Sheets: professors submit preferences through a Google Form, Apps Script scripts read the responses, assign professors to course sections and time slots, and record every edit to the schedule so reviewers can see, undo, or accept changes.

## Prototype Scope

**_Works end to end now_**

- Pipeline: Google Form → Courses > Pull Semester Schedule → Courses > Create blank schedule → Generate schedule → Generated Schedule sheet (instructor, days, time, and a Notes column explaining each assignment)
- Greedy assignment of professors to course sections and time slots, constrained by instructor availability, cannot-teach slots, maximum teaching load, and time conflicts (a professor cannot hold two overlapping sections), with staff priority from the Rank column
- Change tracking on schedule sheets (Schedulr > Change Tracking submenu)
- Course data tools (Courses menu): pull SJSU semester sections, create a blank schedule from a pulled semester, fill a schedule from form responses, and compare room sizes against a Rooms sheet

**_Incomplete / left for the Expo_**

- Scheduling is greedy, with no optimization beyond that
- Room planning is not integrated into schedule generation
- Change tracking and the Sheets UI are tested manually; scheduling logic is covered by automated tests

## System Architecture

![System Architecture](docs/screenshots/sysarch.png)

All logic lives in Google Apps Script bound to one Google Sheet. Change tracking uses onEdit plus hidden `_snap_<SheetName>` mirror sheets to recover old values on bulk edits. Code is synced to Apps Script with clasp.

## Prerequisites

- Google account with access to the Schedulr Google Sheet and Form
- Node.js 20 or newer (the deploy workflow uses Node 20) and npm
- clasp CLI
- Git

## Installation (Project_Source)

1. Clone the repository:

```bash
git clone https://github.com/SJSU-CMPE-195/group-project-team-67.git
cd group-project-team-67
```

2. Install dependencies:

```bash
npm ci
```

3. Install clasp and log in:

```bash
npm install -g @google/clasp
clasp login
```

4. Create your clasp config from the template:

Mac/Linux

```bash
cp .clasp.json.txt .clasp.json
```

Windows (PowerShell)

```powershell
Copy-Item .clasp.json.txt .clasp.json
```

5. Open .clasp.json and replace the placeholder with your Apps Script Script ID (in the Sheet: Extensions → Apps Script → Project Settings → Script ID):

```json
{
  "scriptId": "YOUR_SCRIPT_ID_HERE",
  "rootDir": "schedulr_apps_script"
}
```

6. Push the code to Apps Script:

```bash
clasp push
```

## Installation (Local)

1. Make a copy of the sheets and form
   https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/copy?gid=402727775#gid=402727775 ||
   https://docs.google.com/forms/d/1c1-GnMwr-utMf0g2aXyGNXCMN-2I2RFzwJoN2Vh1Mh8/copy

2. Get permission by going to setting in apps script and turning on Google App Script API
   https://script.google.com/home/usersettings

3. Link the form to the sheet and publish the sheet.

4. Back on the google sheet, delete the Form Responses 1 and change the newest Form Responses to Form Responses 1
   i.e - Form Responses 5 -> Form Responses 1 (this will be fixed)

## Running the Prototype

Demo Sheet: https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/edit?usp=sharing

Demo Sheet (Copyable Template): https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/template/preview

Demo Form: https://forms.gle/BSXZEJVfRYdtAs1t9

1. Submit sample responses through the Google Form. The sheet also needs a Rooms sheet (room and student seats).
2. In the Sheet, open the Schedulr menu and run in order:

   | Step | Menu item                        | What it does                                                                            |
   | ---- | -------------------------------- | --------------------------------------------------------------------------------------- |
   | 1    | Courses > Pull Semester Schedule | Pulls SJSU sections for a semester and course group into a Pull\_ sheet                 |
   | 2    | Courses > Create blank schedule  | Copies a Pull\_ sheet into Generated Schedule with days, times, and instructors cleared |
   | 3    | Build faculty sheet              | Extracts each professor's blocked slots and max load                                    |
   | 4    | Generate schedule                | Assigns professors to sections and time slots from the form responses                   |

   Staff priority comes from the Rank column on the form responses sheet (1 = highest, blank = last).

3. Read the result in the Generated Schedule sheet.
4. Edit any schedule cell, then use the items under Schedulr > Change Tracking:

| Menu item           | What it does                                           |
| ------------------- | ------------------------------------------------------ |
| View Change Log     | Opens Change_Log, grouped by day, newest first         |
| View Changed Rows   | Shows the full row for every row with a tracked change |
| Jump to Next Change | Moves to the next highlighted cell                     |
| Undo Changes        | Steps a changed cell back one edit at a time           |
| Accept All Changes  | Clears highlights and notes, keeps current values      |
| Clear Change Log    | Wipes Change_Log rows (manual only)                    |

5. The Courses menu contains: Pull Semester Schedule, Create blank schedule, Fill in Responses, and Comparing Room Size (Current Page).

## Testing

```bash
npm ci
npm test
```

`npm test` runs a syntax check on every Apps Script file, then the automated tests in `tests/`. The tests load the real `.gs` files into Node with stubbed Google services, so no Google account is needed.

- `unit.test.mjs`: ranking, slot parsing and overlap, normalizers, SJSU schedule parsers
- `schedule_constraints.test.mjs`: runs `runFill()` on mock sheets across ~100 randomized scenarios and checks max load, availability, cannot-teach slots, no overlapping time slots, and rank priority

Change tracking (`onEdit`, undo, accept) and the Sheets UI are verified manually:

1. Submit sample responses through the Google Form.
2. Run Build faculty sheet, then Courses > Create blank schedule, then Generate schedule.
3. Confirm no professor has two overlapping sections.
4. Edit a schedule cell and confirm it appears in Change_Log.
5. Test Undo Changes and Accept All Changes.

## Demo

Demo Video: <https://drive.google.com/file/d/1uY2hpvLbm7qXBEp0BpeCVKY3JAoeizrZ/view?usp=sharing>

### Schedule Output

![Schedule Output](docs/screenshots/schedule.png)

Assigned professors and time slots generated from preferences and constraints.

### Change Log

![Change Log](docs/screenshots/changelog.png)

Keeps track of changes made in different sheets.

## Technical Stack

| Category  | Technology         |
| --------- | ------------------ |
| Backend   | Google Apps Script |
| Data      | Google Sheets      |
| Input     | Google Forms       |
| Scripting | JavaScript         |
| Tools     | Git, clasp         |

## What's Next

Before the Project Expo on December 11:

- Integrate room data into the broader schedule
- Write a user guide for staff who will use the Sheet
- Improve the assignment algorithm beyond greedy
- Confirm with the advisor how the department schedules today and adjust the model

## Project Structure

```
.
├── schedulr_apps_script/   # Apps Script source
│   ├── main.gs             # Menu, faculty sheet, change log
│   ├── snapshotDiff.gs     # Bulk-edit tracking via hidden snapshot sheets
│   ├── courses.gs          # Update schedule from SJSU site
│   ├── pull_semester.gs    # Pull SJSU semester sections
│   ├── blank_schedule.gs   # Create blank schedule from a pulled semester
│   ├── fill_in.gs          # Fill schedule from form responses (assignment logic)
│   ├── rank.gs             # Optional rank-suggestion helper (not run automatically; ranks are typed by hand)
│   ├── compare_rooms.gs    # Compare section sizes with room capacities
│   ├── help.gs             # In-sheet help dialog
│   └── appsscript.json     # Manifest
├── docs/screenshots/       # Demo screenshots
├── Visualization/          # Design visuals
├── .github/workflows/      # CI and deploy workflows
├── tests/                  # Syntax check and automated tests (npm test)
├── .clasp.json.txt         # Clasp config template (copy to .clasp.json)
└── README.md
```

## License

This project is licensed under the <FILL IN> License - see the [LICENSE](LICENSE) file for details.

---

_CMPE 195A/B - Senior Design Project | San Jose State University | Fall 2026_
