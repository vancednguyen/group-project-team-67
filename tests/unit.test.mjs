import test from "node:test";
import assert from "node:assert/strict";
import { loadScripts, plain } from "./helpers.mjs";

const { get } = loadScripts();

test("computeRanks_: seniority tier, then earliest timestamp", () => {
  const computeRanks_ = get("computeRanks_");
  const ranks = plain(
    computeRanks_([
      { email: "a@sjsu.edu", seniority: "N/A", ts: new Date("2026-01-01"), row: 2 },
      { email: "b@sjsu.edu", seniority: "Senior", ts: new Date("2026-01-03"), row: 3 },
      { email: "c@sjsu.edu", seniority: "High Priority", ts: new Date("2026-01-05"), row: 4 },
      { email: "d@sjsu.edu", seniority: "Senior", ts: new Date("2026-01-02"), row: 5 },
    ]),
  );
  assert.deepEqual(ranks, { "c@sjsu.edu": 1, "d@sjsu.edu": 2, "b@sjsu.edu": 3, "a@sjsu.edu": 4 });
});

test("computeRanks_: one rank per email, best tier + earliest ts win; blank emails ignored", () => {
  const computeRanks_ = get("computeRanks_");
  const ranks = plain(
    computeRanks_([
      { email: "A@sjsu.edu", seniority: "N/A", ts: new Date("2026-01-01"), row: 2 },
      { email: "a@sjsu.edu ", seniority: "Senior", ts: new Date("2026-01-09"), row: 3 },
      { email: "", seniority: "High Priority", ts: new Date("2026-01-01"), row: 4 },
      { email: "b@sjsu.edu", seniority: "N/A", ts: new Date("2026-01-02"), row: 5 },
    ]),
  );
  assert.deepEqual(ranks, { "a@sjsu.edu": 1, "b@sjsu.edu": 2 });
});

test("parseSlot_ parses days and times; rejects junk", () => {
  const parseSlot_ = get("parseSlot_");
  const s = plain(parseSlot_("MW 9:00AM-10:15AM"));
  assert.deepEqual(s.dayset, ["M", "W"]);
  assert.equal(s.start, 540);
  assert.equal(s.end, 615);
  assert.equal(parseSlot_("whenever"), null);
  assert.equal(parseSlot_(""), null);
  // "TR" and "Th" style both map to T + R
  assert.deepEqual(plain(parseSlot_("TTh 10:30 AM - 11:45 AM").dayset), ["R", "T"]);
});

test("toMin_ handles noon and midnight", () => {
  const toMin_ = get("toMin_");
  assert.equal(toMin_("12:00PM"), 720);
  assert.equal(toMin_("12:00AM"), 0);
  assert.equal(toMin_("1:30PM"), 810);
});

test("overlap_: shared day AND overlapping time; touching ends do not overlap", () => {
  const { parseSlot_, overlap_ } = { parseSlot_: get("parseSlot_"), overlap_: get("overlap_") };
  const a = parseSlot_("MW 9:00AM-10:15AM");
  assert.equal(overlap_(a, parseSlot_("M 10:00AM-11:00AM")), true);
  assert.equal(overlap_(a, parseSlot_("MW 10:15AM-11:30AM")), false); // back to back
  assert.equal(overlap_(a, parseSlot_("TR 9:00AM-10:15AM")), false); // different days
});

test("covers_: section must sit fully inside an availability window", () => {
  const { parseSlot_, covers_ } = { parseSlot_: get("parseSlot_"), covers_: get("covers_") };
  const window = parseSlot_("TR 10:30AM-11:45AM");
  assert.equal(covers_(window, parseSlot_("TR 10:30AM-11:20AM")), true);
  assert.equal(covers_(window, parseSlot_("TR 10:00AM-11:20AM")), false);
  assert.equal(covers_(window, parseSlot_("MW 10:30AM-11:20AM")), false);
});

test("splitSlots_ drops Friday slots and unparseable entries", () => {
  const splitSlots_ = get("splitSlots_");
  const slots = plain(splitSlots_("MW 9:00AM-10:15AM, F 9:00AM-11:00AM, nonsense"));
  assert.equal(slots.length, 1);
  assert.deepEqual(slots[0].dayset, ["M", "W"]);
});

test("courseCode_ / normalizeCourseCode_ normalize messy input", () => {
  assert.equal(get("courseCode_")("cmpe-131 Software Eng"), "CMPE 131");
  assert.equal(get("courseCode_")("CMPE 195A"), "CMPE 195A");
  assert.equal(get("courseCode_")(""), "");
  assert.equal(get("normalizeCourseCode_")("  se   101 (Section 2)"), "SE 101");
});

test("normalizeValue_ treats 42 and 42.0 as equal (no false change-log entries)", () => {
  const n = get("normalizeValue_");
  assert.equal(n("42"), n(42.0));
  assert.equal(n(null), "");
  assert.equal(n(" abc "), "abc");
  assert.equal(get("formatValueForNote_")(""), "(empty)");
});

test("cbCapacityFor_ ignores HYBRID suffix and unknown rooms", () => {
  const cap = get("cbCapacityFor_");
  const caps = { ENG405: 40 };
  assert.equal(cap(caps, "ENG 405"), 40);
  assert.equal(cap(caps, "ENG405 HYBRID"), 40);
  assert.equal(cap(caps, "XYZ 1"), "");
  assert.equal(cap(caps, ""), "");
});

test("crNormalizeRoom_ / psCourseNumber_ / MAX_COURSE_NUMBER (undergrad filter)", () => {
  assert.equal(get("crNormalizeRoom_")("eng-405"), "ENG405");
  assert.equal(get("psCourseNumber_")("CMPE 195A"), 195);
  assert.ok(get("psCourseNumber_")("CMPE 200") > get("MAX_COURSE_NUMBER"));
});

const SJSU_HTML = `<table>
<tr><th>Section</th><th>Class Number</th><th>Mode of Instruction</th><th>Course Title</th><th>Days</th><th>Times</th><th>Instructor</th><th>Location</th><th>Dates</th><th>Open Seats</th></tr>
<tr><td>CMPE 131 (Section 01)</td><td>1234</td><td>In Person</td><td>Software Eng I</td><td>MW</td><td>09:00AM-10:15AM</td><td>Smith</td><td>ENG 405</td><td>8/20</td><td>3</td></tr>
<tr><td>CMPE 131 (Section 02)</td><td>1235</td><td>In Person</td><td>Software Eng I</td><td>TR</td><td>09:00AM-10:15AM</td><td>Lee</td><td>ENG 406</td><td>8/20</td><td>0</td></tr>
</table>`;

test("psParseSchedule_ / ucParseSjsuSchedule_ parse SJSU schedule HTML", () => {
  for (const fn of ["psParseSchedule_", "ucParseSjsuSchedule_"]) {
    const rows = plain(get(fn)(SJSU_HTML));
    assert.equal(rows.length, 2, fn);
    assert.equal(rows[0].course, "CMPE 131");
    assert.equal(rows[0].section, "1");
    assert.equal(rows[0].openSeats, 3);
    assert.equal(rows[1].openSeats, 0);
  }
});

test("psBuildUrl_ validates inputs", () => {
  const b = get("psBuildUrl_");
  assert.equal(b("current", "fall", "2026"), "https://www.sjsu.edu/classes/schedules/fall-2026.php");
  assert.equal(b("archive", "spring", "2024"), "https://www.sjsu.edu/classes/schedules/archive/spring-2024.php");
  assert.throws(() => b("current", "autumn", "2026"));
  assert.throws(() => b("current", "fall", "26"));
});