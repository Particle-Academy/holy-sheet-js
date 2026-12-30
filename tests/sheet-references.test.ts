import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { Agent } from "../src";

/**
 * A sheet is known by its name alone. `rename_sheet` and `remove_sheet` take
 * everything that names it along: a formula left on the old name reads nothing.
 * Driven by the PHP repo's tests/fixtures/sheet-references/cases.json, which all
 * three engines run. Missing is an error, never a skip.
 */
const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "sheet-references", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "sheet-references", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`sheet-references cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const CASES: { formulas: Any[]; ranges: Any[]; workbooks: Any[]; lint: Any[] } = JSON.parse(readFileSync(FILE, "utf8"));

const opOf = (c: Any): Any => (c.to === null ? { type: "remove_sheet", sheet: c.from } : { type: "rename_sheet", sheet: c.from, name: c.to });

function deepFreeze<T>(value: T): T {
  if (typeof value === "object" && value !== null && !Object.isFrozen(value)) {
    Object.freeze(value);
    Object.values(value).forEach(deepFreeze);
  }
  return value;
}

describe("renaming and removing a sheet", () => {
  it.each(CASES.formulas)("=$formula, $from to $to", (c) => {
    const w = deepFreeze({ sheets: [{ name: "Here", cells: { A1: { formula: c.formula } } }, { name: c.from }] });
    expect((Agent.reduce(w, opOf(c)) as Any).sheets[0].cells.A1).toStrictEqual({ formula: c.result });
  });

  it.each(CASES.ranges)("a chart on $range, $from to $to", (c) => {
    const w = deepFreeze({ sheets: [{ name: "Here", charts: [{ series: [{ values: c.range }] }] }, { name: c.from }] });
    expect((Agent.reduce(w as Any, opOf(c)) as Any).sheets[0].charts[0].series[0].values).toBe(c.result);
  });

  it.each(CASES.workbooks)("$name", (c) => {
    deepFreeze(c);
    const after: Any = Agent.reduce(c.schema, c.op);
    expect(after).toStrictEqual(c.result);
    if (!c.valid) return;
    expect(Agent.validate(after)).toEqual([]);
    expect(Agent.reduce(c.schema, Agent.diff(c.schema, c.result))).toEqual(c.result);
  });

  it("is one op in a diff, though formulas on other sheets change with it", () => {
    const c = CASES.workbooks[0];
    expect(Agent.diff(c.schema, c.result)).toEqual([c.op]);
  });

  it("shares what does not change with the input", () => {
    const c = CASES.workbooks[0];
    const after: Any = Agent.reduce(c.schema, c.op);
    expect(after.sheets[0].cells.A5).toBe(c.schema.sheets[0].cells.A5);
    expect(after.sheets[0].print).toBe(c.schema.sheets[0].print);
  });

  it("writes a chart whose sheet was removed, and reads it back", () => {
    const c = CASES.workbooks[1];
    const read: Any = Agent.read(Agent.toBytes(Agent.reduce(c.schema, c.op) as Any));
    expect(read.sheets[0].charts[0]).toMatchObject({ categories: "#REF!A1:A3", series: [{ values: "#REF!B1:B3" }] });
    expect(read.sheets[0].cells.A1.formula).toBe("#REF!B1*2");
    expect(Agent.validate(read)).toEqual([]);
  });

  it.each(["'", "''", "'a", "'!", '"', '"!', "a", "a!", "é", ":", ":!", "Two!", "#REF!", "#", "]a!", "'''!", "$", "Two!A1:"])(
    "takes a long run of %s in one pass",
    (unit) => {
      const formula = unit.repeat(Math.floor(400_000 / unit.length));
      const start = performance.now();
      Agent.reduce({ sheets: [{ name: "Here", cells: { A1: { formula } } }, { name: "Two" }] } as Any, { type: "rename_sheet", sheet: "Two", name: "New" });
      expect(performance.now() - start).toBeLessThan(3000);
    },
  );
});

describe("#REF! in a formula", () => {
  it.each(CASES.lint)("=$formula is $error", (c) => {
    const errors: Any[] = Agent.lint({ sheets: [{ name: "One", cells: { A1: { value: 5 }, B1: { formula: c.formula } } }, { name: "Two" }] } as Any);
    expect(errors[0]?.error ?? null).toBe(c.error);
    if (c.error === "#REF!") expect(errors[0].hint).toContain("have since been removed");
  });
});
