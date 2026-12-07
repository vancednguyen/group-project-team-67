// End-to-end check of the claim in impl.yaml: assignments stay inside each
// professor's availability and max load, with no overlapping time slots.
// Runs the real runFill() against in-memory mock sheets.
import test from "node:test";
import assert from "node:assert/strict";
import { loadScripts, MockSheet, MockSpreadsheet } from "./helpers.mjs";

const RESP_HEADER = [
  "Timestamp", "Email", "First choice course", "Second choice course", "Third choice course",
  "Availability", "Time slots you cannot teach", "Maximum courses willing to teach", "Seniority", "Rank",
];
const SCHED_HEADER = ["Course", "Section", "Days", "Time", "Instructor", "Location", "Open Seats", "Notes"];

// small seeded PRNG so failures are reproducible
function rng(seed) {
  let s = seed >>> 0;
  return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 2 ** 32);
}

const WINDOWS = [
  "MW 8:00AM-10:15AM", "MW 10:30AM-12:45PM", "MW 1:00PM-3:15PM",
  "TR 8:00AM-10:15AM", "TR 10:30AM-12:45PM", "TR 1:00PM-3:15PM",
];
const COURSES = ["CMPE 101", "CMPE 102", "CMPE 131", "CMPE 133", "CMPE 148", "SE 151"];

function buildScenario(seed, { presetTimes }) {
  const rand = rng(seed);
  const pick = (arr) => arr[Math.floor(rand() * arr.length)];
  const profs = [];
  for (let i = 0; i < 8; i++) {
    const avail = WINDOWS.filter(() => rand() < 0.6);
    const cannot = WINDOWS.filter(() => rand() < 0.15);
    profs.push([
      new Date(2026, 0, 1 + i), `prof${i}@sjsu.edu`,
      pick(COURSES), pick(COURSES), pick(COURSES),
      avail.join(", "), cannot.join(", "), 1 + Math.floor(rand() * 3),
      pick(["High Priority", "Senior", "N/A"]), i + 1,
    ]);
  }
  const sections = [];
  COURSES.forEach((c) => {
    for (let s = 1; s <= 3; s++) {
      const w = presetTimes && rand() < 0.5 ? pick(WINDOWS).split(" ") : ["", ""];
      sections.push([c, s, w[0], w[1], "", "", "", ""]);
    }
  });
  return { profs, sections };
}

function run(seed, opts) {
  const { get } = (globalThis.__loaded ??= {});
  const { profs, sections } = buildScenario(seed, opts);
  const resp = new MockSheet("Form Responses 1", [RESP_HEADER, ...profs]);
  const sched = new MockSheet("Generated Schedule", [SCHED_HEADER, ...sections]);
  const ss = new MockSpreadsheet([resp, sched]);
  const { get: g } = loadScripts({
    SpreadsheetApp: { getActiveSpreadsheet: () => ss },
  });
  g("runFill")("Form Responses 1", "Generated Schedule");
  return { profs, sched: sched.rows.slice(1), g };
}

function checkInvariants(seed, opts) {
  const { profs, sched, g } = run(seed, opts);
  const parseSlot_ = g("parseSlot_");
  const overlap_ = g("overlap_");
  const covers_ = g("covers_");
  const splitSlots_ = g("splitSlots_");
  const byEmail = Object.fromEntries(profs.map((p) => [p[1], p]));
  const perProf = {};

  sched.forEach((row, i) => {
    const [course, , days, time, inst] = row;
    if (!inst) return;
    const p = byEmail[inst];
    assert.ok(p, `seed ${seed}: row ${i + 2} assigned to unknown instructor ${inst}`);
    (perProf[inst] ||= []).push({ course, slot: parseSlot_(`${days} ${time}`), row: i + 2 });
  });

  for (const [email, list] of Object.entries(perProf)) {
    const p = byEmail[email];
    const avail = splitSlots_(p[5]);
    const cannot = splitSlots_(p[6]);
    const label = `seed ${seed} ${email}`;

    assert.ok(list.length <= p[7], `${label}: ${list.length} sections exceeds max load ${p[7]}`);

    list.forEach((a, i) => {
      assert.ok(a.slot, `${label}: row ${a.row} has no parseable day/time`);
      assert.ok(avail.some((w) => covers_(w, a.slot)), `${label}: row ${a.row} outside availability`);
      assert.ok(!cannot.some((x) => overlap_(x, a.slot)), `${label}: row ${a.row} hits a cannot-teach slot`);
      list.slice(i + 1).forEach((b) =>
        assert.ok(!overlap_(a.slot, b.slot), `${label}: rows ${a.row} and ${b.row} overlap`),
      );
    });
  }
  return Object.values(perProf).flat().length;
}

test("no max-load, availability, cannot-teach, or overlap violations (blank schedule)", () => {
  let assigned = 0;
  for (let seed = 1; seed <= 50; seed++) assigned += checkInvariants(seed, { presetTimes: false });
  assert.ok(assigned > 0, "scenario produced no assignments at all; test would be vacuous");
});

test("same invariants when some sections already have day/time set", () => {
  let assigned = 0;
  for (let seed = 100; seed <= 150; seed++) assigned += checkInvariants(seed, { presetTimes: true });
  assert.ok(assigned > 0);
});

test("a professor is only assigned courses they listed as choices", () => {
  for (let seed = 200; seed <= 220; seed++) {
    const { profs, sched, g } = run(seed, { presetTimes: false });
    const code = g("courseCode_");
    const byEmail = Object.fromEntries(profs.map((p) => [p[1], p]));
    sched.forEach(([course, , , , inst]) => {
      if (!inst) return;
      const p = byEmail[inst];
      assert.ok([p[2], p[3], p[4]].map(code).includes(course), `seed ${seed}: ${inst} got ${course}`);
    });
  }
});

test("rank order decides who is served first when two professors want the one section", () => {
  const resp = new MockSheet("Form Responses 1", [
    RESP_HEADER,
    [new Date(2026, 0, 1), "low@sjsu.edu", "CMPE 131", "", "", "MW 9:00AM-10:15AM", "", 1, "N/A", 2],
    [new Date(2026, 0, 2), "high@sjsu.edu", "CMPE 131", "", "", "MW 9:00AM-10:15AM", "", 1, "Senior", 1],
  ]);
  const sched = new MockSheet("Generated Schedule", [SCHED_HEADER, ["CMPE 131", 1, "", "", "", "", "", ""]]);
  const ss = new MockSpreadsheet([resp, sched]);
  const { get } = loadScripts({ SpreadsheetApp: { getActiveSpreadsheet: () => ss } });
  get("runFill")("Form Responses 1", "Generated Schedule");
  assert.equal(sched.rows[1][4], "high@sjsu.edu");
});