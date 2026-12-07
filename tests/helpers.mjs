// Loads the Apps Script (.gs) files into a Node vm context with a minimal
// Google-services stub, so pure logic can be tested without a Google account.
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";

const SCRIPT_DIR = path.resolve("schedulr_apps_script");

// Chainable no-op: any property access or call returns another no-op.
function noop() {
  const fn = function () {
    return noop();
  };
  return new Proxy(fn, {
    get: (_t, prop) => (prop === Symbol.toPrimitive ? () => "" : noop()),
    apply: () => noop(),
  });
}

// Wrap a partial stub so anything it doesn't define falls back to the no-op.
function withFallback(partial) {
  const fallback = noop();
  return new Proxy(partial, {
    get: (t, prop) => (prop in t ? t[prop] : fallback[prop]),
  });
}

export function loadScripts(overrides = {}) {
  if (overrides.SpreadsheetApp) overrides.SpreadsheetApp = withFallback(overrides.SpreadsheetApp);
  const sandbox = {
    console,
    SpreadsheetApp: noop(),
    HtmlService: noop(),
    PropertiesService: noop(),
    ScriptApp: noop(),
    UrlFetchApp: noop(),
    Session: { getActiveUser: () => ({ getEmail: () => "test@sjsu.edu" }), getScriptTimeZone: () => "America/Los_Angeles" },
    Utilities: { formatDate: (d) => d.toISOString() },
    ...overrides,
  };
  const ctx = vm.createContext(sandbox);
  const files = fs.readdirSync(SCRIPT_DIR).filter((f) => f.endsWith(".gs")).sort();
  for (const f of files) {
    vm.runInContext(fs.readFileSync(path.join(SCRIPT_DIR, f), "utf8"), ctx, {
      filename: path.join(SCRIPT_DIR, f),
    });
  }
  // Evaluate any name (function or top-level const) inside the script context.
  const get = (name) => vm.runInContext(name, ctx);
  return { ctx, get };
}

// Values created inside the vm have a different realm; round-trip for deepEqual.
export const plain = (v) => JSON.parse(JSON.stringify(v));

// ---- Minimal in-memory Sheet / Spreadsheet mock ----
export class MockSheet {
  constructor(name, rows) {
    this.name = name;
    this.rows = rows.map((r) => r.slice());
  }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return Math.max(0, ...this.rows.map((r) => r.length)); }
  getDataRange() { return this.getRange(1, 1, this.getLastRow(), this.getLastColumn()); }
  getRange(r, c, nr = 1, nc = 1) { return new MockRange(this, r, c, nr, nc); }
  insertColumnAfter(n) { this.rows.forEach((row) => row.splice(n, 0, "")); }
  deleteColumn(n) { this.rows.forEach((row) => row.splice(n - 1, 1)); }
  setFrozenRows() {}
  autoResizeColumns() {}
}

class MockRange {
  constructor(sheet, r, c, nr, nc) { Object.assign(this, { sheet, r, c, nr, nc }); }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sheet.rows[this.r - 1 + i] || [];
      const vals = [];
      for (let j = 0; j < this.nc; j++) {
        const v = row[this.c - 1 + j];
        vals.push(v === undefined ? "" : v);
      }
      out.push(vals);
    }
    return out;
  }
  setValues(vals) {
    vals.forEach((rowVals, i) => {
      const idx = this.r - 1 + i;
      while (this.sheet.rows.length <= idx) this.sheet.rows.push([]);
      rowVals.forEach((v, j) => (this.sheet.rows[idx][this.c - 1 + j] = v));
    });
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  getValue() { return this.getValues()[0][0]; }
  clearContent() {
    return this.setValues(Array.from({ length: this.nr }, () => Array(this.nc).fill("")));
  }
  setNumberFormat() { return this; }
  setFontWeight() { return this; }
  getRow() { return this.r; }
  getColumn() { return this.c; }
}

export class MockSpreadsheet {
  constructor(sheets) { this.sheets = sheets; }
  getSheetByName(n) { return this.sheets.find((s) => s.name === n) || null; }
  getSheets() { return this.sheets; }
}