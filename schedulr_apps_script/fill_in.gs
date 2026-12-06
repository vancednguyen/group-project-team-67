// ---------- CONFIG ----------
const ROUND_BY_CHOICE = true; // true: everyone's 1st choice is placed (in priority order), then 2nd choices, etc.
// false: each professor gets all their picks before the next professor starts
const INSTRUCTOR_AS_NAME = false; // false: writes the email; true: "first.last@sjsu.edu" -> "First Last"

const GENERATED_SCHEDULE_SHEET = "Generated Schedule";

// ---------- UI: pick the two sheets ----------
function fill_in_responses() {
  const names = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .map((s) => s.getName())
    .filter((n) => !/^_snap_/i.test(n));
  const resp = names.filter((n) => /form response/i.test(n));
  const sched = names.filter((n) => /schedule/i.test(n));
  if (!resp.length || !sched.length) {
    SpreadsheetApp.getUi().alert(
      'Could not find a sheet with "Form Response" and a sheet with "Schedule" in its name.',
    );
    return;
  }
  const j = (a) => JSON.stringify(a).replace(/</g, "\\u003c");
  const html = HtmlService.createHtmlOutput(
    "<style>body{font-family:Arial,sans-serif;padding:12px}label{display:block;margin-top:12px;font-weight:bold}" +
      "select{width:100%;padding:6px}button{margin-top:18px;padding:8px 16px}#msg{margin-top:14px;white-space:pre-wrap;font-size:13px}</style>" +
      '<label>Form responses sheet</label><select id="resp"></select>' +
      '<label>Schedule sheet to fill in</label><select id="sched"></select>' +
      '<button id="go" onclick="run()">Fill schedule</button>' +
      '<div id="msg"></div>' +
      "<script>" +
      'function opt(id,arr){var s=document.getElementById(id);arr.forEach(function(n){var o=document.createElement("option");o.value=n;o.textContent=n;s.appendChild(o);});}' +
      'opt("resp",' +
      j(resp) +
      ');opt("sched",' +
      j(sched) +
      ");" +
      'function run(){var b=document.getElementById("go"),m=document.getElementById("msg");b.disabled=true;m.textContent="Working...";' +
      "google.script.run.withSuccessHandler(function(r){m.textContent=r;b.disabled=false;})" +
      '.withFailureHandler(function(e){m.textContent="Error: "+e.message;b.disabled=false;})' +
      '.runFill(document.getElementById("resp").value,document.getElementById("sched").value);}' +
      "</script>",
  )
    .setWidth(400)
    .setHeight(420);
  SpreadsheetApp.getUi().showModalDialog(
    html,
    "Fill in schedule from responses",
  );
}

// ---------- Main logic ----------
function runFill(respName, schedName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const profs = readProfessors_(ss.getSheetByName(respName));
  const schedSheet = ss.getSheetByName(schedName);
  removeWaitlistedColumn_(schedSheet);
  const sched = readSchedule_(schedSheet);

  // sections already given to a professor on a previous run count toward their max
  const byId = {};
  profs.forEach((p) => {
    p.existing = 0;
    byId[p.email.toLowerCase()] = p;
    byId[nameFromEmail_(p.email).toLowerCase()] = p;
  });
  sched.sections.forEach((s) => {
    const p = s.instructor && byId[s.instructor.toLowerCase()];
    if (!p) return;
    p.sections.push(s);
    if (s.preset) p.slots.push(s.preset);
    p.existing++;
  });

  // slot usage so far (spreads professors across slots)
  const usage = {};
  sched.sections.forEach((s) => {
    if (s.preset) usage[s.preset.key] = (usage[s.preset.key] || 0) + 1;
  });

  // build the order in which (professor, choice) pairs are processed
  const maxPicks = Math.max(1, ...profs.map((p) => p.max));
  const tasks = [];
  if (ROUND_BY_CHOICE) {
    for (let p = 0; p < maxPicks; p++)
      profs.forEach((prof) => tasks.push([prof, p]));
  } else {
    profs.forEach((prof) => {
      for (let p = prof.existing; p < prof.max; p++) tasks.push([prof, p]);
    });
  }

  tasks.forEach(([prof, p]) => {
    if (p < prof.existing) return; // those picks were made on an earlier run
    if (prof.sections.length >= prof.max || !prof.choices.length) return;
    // choices beyond the 3rd pick cycle back (extra sections of their favorites)
    const pick = prof.picks[p % prof.picks.length];
    const how =
      p < prof.picks.length
        ? "their " + pick.label + " choice"
        : "an extra section of their " + pick.label + " choice";
    assignSection_(prof, pick.code, sched.sections, usage, how);
  });

  // write results
  const c = sched.cols;
  const notesCol = ensureNotesColumn_(schedSheet, c.seats);
  let notesRange = null,
    notesVals = null;
  if (sched.sections.length) {
    const lastRow = Math.max(...sched.sections.map((x) => x.row));
    notesRange = schedSheet.getRange(2, notesCol + 1, lastRow - 1, 1);
    notesVals = notesRange.getValues();
  }
  let filled = 0;
  sched.sections.forEach((s) => {
    if (!s.assignedTo) return;
    filled++;
    schedSheet.getRange(s.row, c.inst + 1).setValue(s.assignedTo);
    if (s.outDays) {
      const d = schedSheet.getRange(s.row, c.days + 1);
      d.setNumberFormat("@");
      d.setValue(s.outDays);
      const t = schedSheet.getRange(s.row, c.time + 1);
      t.setNumberFormat("@");
      t.setValue(s.outTime);
    }
    notesVals[s.row - 2][0] = s.note || "";
  });
  if (notesRange) notesRange.setValues(notesVals);
  refreshOpenSeats_(ss, schedSheet, c);

  const unfilled = sched.sections.filter((s) => !s.instructor && !s.assignedTo);
  const short = profs.filter((p) => p.sections.length < p.max);
  return (
    "Filled " +
    filled +
    " section(s).\n\n" +
    (unfilled.length
      ? "Still open (" +
        unfilled.length +
        "):\n" +
        unfilled
          .map(
            (s) =>
              "  row " +
              s.row +
              ": " +
              s.code +
              (s.section ? " - " + s.section : ""),
          )
          .join("\n") +
        "\n\n"
      : "All sections filled.\n\n") +
    (short.length
      ? "Professors below their max:\n" +
        short
          .map(
            (p) =>
              "  " + p.email + " got " + p.sections.length + " of " + p.max,
          )
          .join("\n")
      : "")
  );
}

function assignSection_(prof, code, sections, usage, how) {
  const candidates = sections.filter(
    (s) => !s.instructor && !s.assignedTo && s.code === code,
  );
  for (const s of candidates) {
    let slot = null;
    if (s.preset) {
      // section already has day/time -> must match availability
      if (s.fixedUnknown) slot = "any";
      else if (
        fits_(prof, s.preset) &&
        prof.avail.some((a) => covers_(a, s.preset))
      )
        slot = s.preset;
    } else {
      // pick the least-used slot this professor can teach
      slot =
        prof.avail
          .filter((a) => fits_(prof, a))
          .sort((a, b) => (usage[a.key] || 0) - (usage[b.key] || 0))[0] || null;
    }
    if (!slot) continue;

    s.assignedTo = INSTRUCTOR_AS_NAME ? nameFromEmail_(prof.email) : prof.email;
    if (slot !== "any") {
      prof.slots.push(slot);
      usage[slot.key] = (usage[slot.key] || 0) + 1;
      if (!s.preset) {
        s.outDays = slot.days;
        s.outTime = slot.timeText;
      }
    }
    s.note = buildNote_(prof, code, how, slot, s);
    prof.sections.push(s);
    return true;
  }
  return false;
}

// Notes column text: why this professor got this section, whether the day/time
// fit their stated availability, and their seniority ranking
function buildNote_(prof, code, how, slot, sec) {
  let timeNote;
  if (slot === "any")
    timeNote =
      "day/time was already set on the schedule, so it was not checked against their availability";
  else if (sec.preset)
    timeNote =
      "existing day/time (" +
      sec.preset.days +
      " " +
      sec.preset.timeText +
      ") is within their availability";
  else
    timeNote =
      "day/time (" +
      slot.days +
      " " +
      slot.timeText +
      ") is within their availability";
  const level = /^(n\/?a|)$/i.test(prof.seniority)
    ? ""
    : " (" + prof.seniority + ")";
  const rankNote =
    prof.rank === Infinity
      ? "unranked" + level
      : "seniority ranking #" + prof.rank + level;
  return "Assigned " + code + " as " + how + "; " + timeNote + "; " + rankNote;
}

// not blocked by "cannot teach" and no overlap with their other sections
function fits_(prof, slot) {
  return (
    !prof.cannot.some((x) => overlap_(x, slot)) &&
    !prof.slots.some((x) => overlap_(x, slot))
  );
}

// ---------- Readers ----------
function readProfessors_(sh) {
  if (!sh) throw new Error("Responses sheet not found.");
  const data = sh.getDataRange().getValues();
  const h = data[0].map((x) => String(x).trim().toLowerCase());
  const col = (re) => h.findIndex((x) => re.test(x));
  const c = {
    ts: col(/timestamp/),
    email: col(/^email/),
    c1: col(/first choice/),
    c2: col(/second choice/),
    c3: col(/third choice/),
    avail: col(/^availability/),
    cannot: col(/cannot/),
    max: col(/maximum/),
    rank: col(/^rank$/),
    seniority: col(/seniority/),
  };
  const missing = Object.keys(c).filter(
    (k) => k !== "rank" && k !== "seniority" && c[k] < 0,
  );
  if (missing.length)
    throw new Error(
      "Missing columns in " + sh.getName() + ": " + missing.join(", "),
    );

  const profs = [];
  data.slice(1).forEach((r) => {
    const email = String(r[c.email]).trim();
    if (!email) return;
    let rank = c.rank >= 0 ? parseInt(r[c.rank], 10) : NaN; // Rank column, entered manually by admin (1 = highest priority)
    if (!(rank >= 1)) rank = Infinity; // empty/invalid rank = last
    const t =
      r[c.ts] instanceof Date ? r[c.ts].getTime() : new Date(r[c.ts]).getTime();
    const picks = [r[c.c1], r[c.c2], r[c.c3]]
      .map((v, i) => ({
        code: courseCode_(v),
        label: ["1st", "2nd", "3rd"][i],
      }))
      .filter((x) => x.code);
    const seniority =
      (c.seniority >= 0 && String(r[c.seniority]).trim()) || "N/A";
    profs.push({
      email,
      rank,
      seniority,
      picks,
      ts: isNaN(t) ? Infinity : t,
      choices: picks.map((x) => x.code),
      avail: splitSlots_(r[c.avail]),
      cannot: splitSlots_(r[c.cannot]),
      max: parseInt(r[c.max], 10) || 1,
      sections: [],
      slots: [],
    });
  });
  // rank 1 first, then earliest timestamp
  profs.sort((a, b) => a.rank - b.rank || a.ts - b.ts);
  return profs;
}

function readSchedule_(sh) {
  if (!sh) throw new Error("Schedule sheet not found.");
  const data = sh.getDataRange().getValues();
  let hr = -1,
    cols = null;
  for (let i = 0; i < Math.min(data.length, 15) && hr < 0; i++) {
    const h = data[i].map((x) => String(x).trim().toLowerCase());
    const c = {
      course: h.findIndex((x) => /^course/.test(x)),
      inst: h.findIndex((x) => /instructor|professor|faculty/.test(x)),
      days: h.findIndex((x) => /^days?$/.test(x)),
      time: h.findIndex((x) => /^time/.test(x)),
      section: h.findIndex((x) => /^section/.test(x)),
      wait: h.findIndex((x) => /^wait/.test(x)),
      seats: h.findIndex((x) => /^open\s*seats?/.test(x)),
      loc: h.findIndex((x) => /^(location|room)/.test(x)),
      notes: h.findIndex((x) => /^notes?$/.test(x)),
    };
    if (c.course >= 0 && c.inst >= 0 && c.days >= 0 && c.time >= 0) {
      hr = i;
      cols = c;
    }
  }
  if (hr < 0)
    throw new Error(
      "Could not find a header row with Course, Days, Time and Instructor in " +
        sh.getName(),
    );

  const sections = [];
  for (let i = hr + 1; i < data.length; i++) {
    const code = courseCode_(data[i][cols.course]);
    if (!code) continue;
    const days = String(data[i][cols.days]).trim(),
      time = String(data[i][cols.time]).trim();
    const sec = {
      row: i + 1,
      code,
      section: cols.section >= 0 ? String(data[i][cols.section]).trim() : "",
      instructor: String(data[i][cols.inst]).trim(),
    };
    if (days && time) {
      sec.preset = parseSlot_(days + " " + time);
      if (!sec.preset) sec.fixedUnknown = true;
    }
    sections.push(sec);
  }
  return { sections, cols };
}

// ---------- Helpers ----------
function courseCode_(v) {
  const m = String(v || "")
    .toUpperCase()
    .match(/([A-Z]{2,5})\s*-?\s*(\d{1,3}[A-Z]?)\b/);
  return m ? m[1] + " " + m[2] : "";
}

function parseSlot_(s) {
  const m = String(s)
    .trim()
    .match(
      /^([A-Za-z]+)\s*[\u2014\u2013-]?\s*(\d{1,2}:\d{2}\s*[AP]M)\s*[\u2014\u2013-]\s*(\d{1,2}:\d{2}\s*[AP]M)$/i,
    );
  if (!m) return null;
  const dayset = m[1].replace(/th/gi, "R").toUpperCase().split("").sort();
  const start = toMin_(m[2]),
    end = toMin_(m[3]);
  return {
    days: m[1],
    dayset,
    start,
    end,
    timeText: m[2].replace(/\s/g, "") + "-" + m[3].replace(/\s/g, ""),
    key: dayset.join("") + " " + start + "-" + end,
  };
}

function splitSlots_(v) {
  // Friday slots are ignored
  return String(v || "")
    .split(",")
    .map((x) => parseSlot_(x.trim()))
    .filter((s) => s && !s.dayset.includes("F"));
}

function toMin_(t) {
  const m = t.replace(/\s/g, "").match(/^(\d{1,2}):(\d{2})([AP])M$/i);
  let h = parseInt(m[1], 10) % 12;
  if (m[3].toUpperCase() === "P") h += 12;
  return h * 60 + parseInt(m[2], 10);
}

// an availability window covers a section if the section's days are all in the window's
// days and its start/end fall inside the window (e.g. TR 10:30-11:45 covers TR 10:30-11:20)
function covers_(avail, slot) {
  return (
    slot.dayset.every((d) => avail.dayset.includes(d)) &&
    avail.start <= slot.start &&
    slot.end <= avail.end
  );
}

function overlap_(a, b) {
  return (
    a.dayset.some((d) => b.dayset.includes(d)) &&
    a.start < b.end &&
    b.start < a.end
  );
}

function nameFromEmail_(e) {
  return e
    .split("@")[0]
    .split(".")
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
    .join(" ");
}

// On Accept All Changes: if the admin edited Days or Time on the Generated Schedule,
// rewrite the day/time part of that row's Notes so it matches the sheet and re-check
// it against the professor's availability. Notes the admin wrote by hand are left alone.
function refreshScheduleNotes_(ss, ids) {
  const sheet = ss.getSheetByName(GENERATED_SCHEDULE_SHEET);
  if (!sheet) return;
  const { cols } = readSchedule_(sheet);
  if (cols.notes < 0) return;

  const rows = {};
  ids.forEach((id) => {
    const parts = id.split("!");
    if (parts[0] !== GENERATED_SCHEDULE_SHEET) return;
    const r = sheet.getRange(parts[1]);
    const col = r.getColumn() - 1;
    if (col === cols.days || col === cols.time) rows[r.getRow()] = true;
  });
  const rowNums = Object.keys(rows).map(Number);
  if (!rowNums.length) return;

  const byId = {};
  try {
    readProfessors_(getFormResponsesSheet_(ss)).forEach((p) => {
      byId[p.email.toLowerCase()] = p;
      byId[nameFromEmail_(p.email).toLowerCase()] = p;
    });
  } catch (err) {
    console.error(err);
  }

  rowNums.forEach((row) => {
    const vals = sheet
      .getRange(row, 1, 1, sheet.getLastColumn())
      .getValues()[0];
    const note = String(vals[cols.notes] || "");
    if (!/^Assigned /.test(note)) return;
    const parts = note.split("; ");
    const i = parts.findIndex((x) => /^(existing )?day\/time/.test(x));
    if (i < 0) return;

    const days = String(vals[cols.days]).trim();
    const time = String(vals[cols.time]).trim();
    const slot = parseSlot_(days + " " + time);
    const prof = byId[String(vals[cols.inst]).trim().toLowerCase()];
    let text;
    if (!days || !time) text = "day/time was removed by the admin";
    else if (!slot || !prof)
      text =
        "day/time (" +
        days +
        " " +
        time +
        ") was changed by the admin and was not checked against availability";
    else {
      const ok = prof.avail.some((a) => covers_(a, slot));
      text =
        "day/time (" +
        days +
        " " +
        time +
        ") was changed by the admin and is " +
        (ok ? "within" : "outside") +
        " their listed availability";
    }
    parts[i] = text;
    sheet.getRange(row, cols.notes + 1).setValue(parts.join("; "));
  });
}

// The Generated Schedule has no Waitlisted column; remove it if the sheet still has one.
function removeWaitlistedColumn_(sheet) {
  if (!sheet || sheet.getLastColumn() < 1) return;
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  for (let i = h.length - 1; i >= 0; i--) {
    if (/^wait(list|listed)?$/i.test(String(h[i]).trim()))
      sheet.deleteColumn(i + 1);
  }
}

// Open Seats = student capacity of the room in Location (from the Rooms sheet).
// Blank location, or a room not in the Rooms sheet, leaves Open Seats blank.
function refreshOpenSeats_(ss, sheet, cols) {
  if (cols.seats < 0 || cols.loc < 0) return;
  const rooms = ss.getSheetByName("Rooms");
  const last = sheet.getLastRow();
  if (!rooms || last < 2) return;
  const cap = cbReadRoomCapacities_(rooms);
  const loc = sheet.getRange(2, cols.loc + 1, last - 1, 1).getValues();
  sheet
    .getRange(2, cols.seats + 1, last - 1, 1)
    .setValues(loc.map((r) => [cbCapacityFor_(cap, r[0])]));
}
