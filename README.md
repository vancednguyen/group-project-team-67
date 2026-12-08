# Schedulr

> A constraint-based faculty scheduling tool that assigns professors to course sections and time slots based on their preferences, availability, and staff rank.

## Team

| Name   | GitHub                                           | Email                      |
| ------ | ------------------------------------------------ | -------------------------- |
| Nick   | [@nick-mama](https://github.com/nick-mama)       | nickjason.mamaoag@sjsu.edu |
| Vance  | [@vancednguyen](https://github.com/vancednguyen) | vance.nguyen@sjsu.edu      |
| Yashas | [@YashSat21](https://github.com/YashSat21)       | yashas.satheesh@sjsu.edu   |

**Advisor:** Professor Rojas

---

## Project Description

Departments plan CMPE and SE course offerings in manual spreadsheets, which makes it hard to balance faculty preferences, availability, and workload without creating conflicts. Schedulr runs inside Google Sheets: professors submit preferences through a Google Form, Apps Script pulls the real SJSU section list, builds a blank schedule with room capacities, fills in instructors, days, and times from the form responses, and records every edit so reviewers can see, undo, or accept changes.

## Prototype Scope

**_Works end to end now_**

- Pipeline: Google Form → Pull semester schedule → Create blank schedule → Generate schedule → `Generated Schedule` sheet (instructor, days, time, and a Notes column explaining each assignment)
- Greedy assignment of professors to sections. Each professor is placed only in slots inside their availability, outside their "cannot teach" slots, within their maximum course load, and never in two overlapping day/time slots
- Staff priority from a manually entered `Rank` column on the form responses sheet (1 = highest, blank = last). Rank decides who is placed first
- Change tracking on all schedule sheets: edited cells are highlighted with a note showing the history, every edit is written to `Change_Log` (grouped by day, newest first), and changes can be undone one step at a time or accepted
- Course data tools (Courses menu): pull SJSU sections (undergraduate only), create a blank schedule from a pulled semester using room capacities from the `Rooms` sheet, fill a schedule from form responses, and compare room sizes to find possible room swaps

**_Incomplete / left for the Expo_**

- Scheduling is greedy, with no optimization beyond that
- Room planning is not integrated into schedule generation (rooms are only used for capacity and the swap report)
- No automated unit tests yet; `npm test` is a syntax check only

## System Architecture

![System Architecture](docs/screenshots/sysarch.png)

All logic lives in Google Apps Script bound to one Google Sheet. Change tracking uses `onEdit` plus hidden `_snap_<SheetName>` mirror sheets to recover old values on bulk edits (paste, fill, delete). Code is synced to Apps Script with clasp.

## Prerequisites

- Google account with access to the Schedulr Google Sheet and Form
- Node.js 20 or newer (CI and deploy use Node 20) and npm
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

5. Open `.clasp.json` and replace the placeholder with your Apps Script Script ID (in the Sheet: Extensions → Apps Script → Project Settings → Script ID):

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

7. One-time authorization and triggers. In the Apps Script editor, run each of these once:

   | Function                  | Why                                                                                   |
   | ------------------------- | ------------------------------------------------------------------------------------- |
   | `authorizeSchedulr`       | Grants permission to fetch the SJSU schedule pages (needed by Pull Semester Schedule) |
   | `installStructureTrigger` | Rebuilds change-tracking snapshots when rows or columns are inserted or deleted       |

## Installation (Local)

1. Make a copy of the sheet and the form:
   - Sheet: https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/copy?gid=402727775#gid=402727775
   - Form: https://docs.google.com/forms/d/1c1-GnMwr-utMf0g2aXyGNXCMN-2I2RFzwJoN2Vh1Mh8/copy

2. Turn on the Google Apps Script API: https://script.google.com/home/usersettings

3. Link the form to the copied sheet (Form → Responses → Link to Sheets) and publish the sheet.

4. The scripts find the response tab by its column headers (Email plus course-choice columns), so the tab does not need to be named `Form Responses 1`. If a response tab such as `Form Responses 2` is not picked up, delete the old response tabs so only one remains.

5. Run the one-time functions from step 7 above (`authorizeSchedulr`, `installStructureTrigger`) in the copied sheet's Apps Script project.

## Running the Prototype

Demo Sheet: https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/edit?usp=sharing

Demo Sheet (Copyable Template): https://docs.google.com/spreadsheets/d/1lojaKJ_upQNaAoNeLLrqR7sFTTfOgHD1zpiIz_9MTRs/template/preview

Demo Form: https://forms.gle/BSXZEJVfRYdtAs1t9

The sheet needs a `Rooms` sheet (columns Room and Student Seats) and form responses that include Email, first/second/third choice course, availability, time slots you cannot teach, maximum courses, and seniority.

1. Submit sample responses through the Google Form.
2. On the form responses sheet, enter each staff member's `Rank` manually (1 = highest priority, blank = last).
3. In the Sheet, open the **Schedulr** menu and run in order:

   | Step | Menu item                        | What it does                                                                                                                             |
   | ---- | -------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
   | 1    | Courses → Pull Semester Schedule | Pulls SJSU sections for a chosen semester, year, and course group into a new `Pull_...` sheet                                            |
   | 2    | Courses → Create blank schedule  | Copies a `Pull_` sheet to `Generated Schedule`, clears days, time, and instructor, and sets Open Seats to the room capacity from `Rooms` |
   | 3    | Build faculty sheet              | Builds a `Faculty` sheet with each professor's email, unavailable slots, and max load                                                    |
   | 4    | Generate schedule                | Fills instructor, days, time, and Notes on `Generated Schedule` from the form responses                                                  |

   `Courses → Fill in Responses` does the same fill as Generate schedule but lets you choose which response sheet and schedule sheet to use.

4. Read the result in the `Generated Schedule` sheet. The Notes column says which choice each professor got, whether the day/time fits their availability, and their rank.
5. Edit any schedule cell, then use the change-tracking items in the Schedulr menu:

   | Menu item           | What it does                                           |
   | ------------------- | ------------------------------------------------------ |
   | View Change Log     | Opens `Change_Log`, grouped by day, newest first       |
   | View Changed Rows   | Shows the full row for every row with a tracked change |
   | Jump to Next Change | Moves to the next highlighted cell                     |
   | Undo Changes        | Steps each changed cell back one edit                  |
   | Accept All Changes  | Clears highlights and notes, keeps current values      |
   | Clear Change Log    | Wipes `Change_Log` rows (manual only)                  |

6. To look for room swaps, open a schedule sheet (first columns Course, Section, Days, with Times, Location, and Open Seats) and run **Courses → Comparing Room Size (Current Page)**. It lists sections with 0 open seats that could trade rooms with a section at the same day and time that has more than 2 open seats and a room at least as large. Results go to `Room_Swap_Options`.
7. **Help / How to use** opens an in-sheet guide.

A longer walkthrough for instructors is in [docs/tutorial_guide_doc.md](docs/tutorial_guide_doc.md).

## Testing

`npm test` runs `tests/syntax_check.mjs`, which syntax-checks every `.gs` file in `schedulr_apps_script/`. Google authentication means the scripts cannot be executed outside Google Sheets, so behavior is verified manually. CI (`.github/workflows/ci.yml`) runs `npm test` on every push and pull request to `main`.

Automated unit tests are not included yet. To test manually:

1. Submit sample responses through the Google Form. To generate many at once: on the form, open the three-dot menu → Apps Script, set `const N = 2;` in `adding_test_data` to the number of test responses wanted (larger numbers take longer), save, select `submitTestResponses` instead of `randomEmail`, and run it.
2. Enter a `Rank` for the test professors on the form responses sheet.
3. Run Courses → Pull Semester Schedule, then Courses → Create blank schedule.
4. Run Build faculty sheet, then Generate schedule.
5. Confirm `Generated Schedule` contains assigned professors, days, and times.
6. Confirm no professor is assigned to two sections with overlapping days and times, and no professor exceeds their maximum load.
7. Edit a schedule cell and confirm the change appears in `Change_Log`.
8. Test Undo Changes and Accept All Changes.

## Demo

Demo Video: <https://drive.google.com/file/d/1uY2hpvLbm7qXBEp0BpeCVKY3JAoeizrZ/view?usp=sharing>

### Schedule Output

![Schedule Output](docs/screenshots/schedule.png)

Assigned professors and time slots generated from preferences and constraints.

### Change Log

![Change Log](docs/screenshots/changelog.png)

Keeps track of changes made in different sheets.

## Technical Stack

| Category  | Technology                 |
| --------- | -------------------------- |
| Backend   | Google Apps Script         |
| Data      | Google Sheets              |
| Input     | Google Forms               |
| Scripting | JavaScript                 |
| Tools     | Git, clasp, GitHub Actions |

## What's Next

Before the Project Expo on December 11:

- Integrate room data into schedule generation (currently only used for capacity and swap suggestions)
- Add automated unit tests and run them in CI
- Improve the assignment algorithm beyond greedy
- Confirm with the advisor how the department schedules today and adjust the model

## Project Structure

```
.
├── schedulr_apps_script/   # Apps Script source (pushed by clasp)
│   ├── main.gs             # Menu, form parsing, faculty sheet, change log
│   ├── snapshotDiff.gs     # Bulk-edit tracking via hidden snapshot sheets
│   ├── fill_in.gs          # Fill schedule from form responses
│   ├── pull_semester.gs    # Pull SJSU semester sections
│   ├── blank_schedule.gs   # Create blank schedule from a pulled semester
│   ├── compare_rooms.gs    # Compare section sizes with room capacities
│   ├── courses.gs          # Update schedule from the SJSU Fall 2026 page (not in the menu)
│   ├── rank.gs             # Automatic rank calculation (not wired in; rank is entered manually)
│   ├── help.gs             # In-sheet help dialog
│   └── appsscript.json     # Manifest
├── schedule_generator/     # Early prototype of the generator (not pushed)
├── tests/                  # syntax_check.mjs (npm test)
├── docs/                   # Instructor guide and screenshots
├── Visualization/          # Design visuals
├── .github/workflows/      # CI and deploy workflows
├── .clasp.json.txt         # Clasp config template (copy to .clasp.json)
└── README.md
```

## License

This project is licensed under the <FILL IN> License - see the [LICENSE](LICENSE) file for details.

---

_CMPE 195A/B - Senior Design Project | San Jose State University | Fall 2026_
