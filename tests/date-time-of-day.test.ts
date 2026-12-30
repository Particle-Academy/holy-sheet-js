import { describe, expect, it } from "vitest";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { Agent, unzipSync } from "../src";
import { odsPackage } from "./ods-fixtures";

/**
 * A date cell keeps the whole value the file has. The time of day of a number
 * formatted as a date was lost on reading and again on writing, and text in a
 * date-formatted cell was written as day zero.
 *
 * Driven by the PHP repo's tests/fixtures/date-time/cases.json, which all three
 * engines run. Missing is an error, never a skip.
 */
const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "date-time", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "date-time", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`date-time cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const { cases: CASES, results: RESULTS, formulas: FORMULAS, ods: ODS }: { cases: Any[]; results: Any[]; formulas: Any[]; ods: Any[] } = JSON.parse(readFileSync(FILE, "utf8"));

const write = (cell: Any): Uint8Array => Agent.toBytes({ sheets: [{ name: "S", cells: { A1: cell } }] } as Any);
const a1 = (read: Any): Any => read.sheets[0].cells.A1;

it.each(RESULTS.map((r) => [r.value, r.type] as const))("writes the stored formula result %j with its type", (value, type) => {
  const bytes = write({ value: null, formula: "B1", computedValue: value });
  const xml = new TextDecoder().decode(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!);
  expect(xml).toContain(`<c r="A1"${type === "" ? "" : ` t="${type}"`}><f>`);
  expect(a1(Agent.read(bytes)).computedValue).toBe(value);
});

it.each(FORMULAS.map((r) => [r.formula, r.value, r.type] as const))("returns the result of =%s as the same kind of value", (formula, value, type) => {
  const bytes = Agent.toBytes({ sheets: [{ name: "S", cells: { A1: { value: 7 }, B1: { formula, computedValue: value } } }] } as Any);
  const read = Agent.read(bytes) as Any;
  expect(new TextDecoder().decode(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!)).toContain(`<c r="B1" t="${type}"`);
  expect(read.sheets[0].cells.B1).toMatchObject({ formula, computedValue: value });
  // And once more, as a file that is opened and saved.
  expect((Agent.read(Agent.toBytes(read)) as Any).sheets).toEqual(read.sheets);
});

describe("a date cell keeps the whole value the file has", () => {
  it("has the shared cases", () => {
    expect(CASES.length).toBeGreaterThan(15);
  });

  it.each(CASES.map((c) => [c.what, c] as const))("%s", (_what, c) => {
    const read: Any = Agent.read(write({ value: c.write, format: { formatCode: c.code } }));
    expect(a1(read)).toEqual({ value: c.read, format: c.format });
    expect(Agent.validate(read)).toEqual([]);

    const again = Agent.toBytes(read);
    expect((Agent.read(again) as Any).sheets).toEqual(read.sheets);
    if (c.serial !== null) {
      const xml = new TextDecoder().decode(unzipSync(again)["xl/worksheets/sheet1.xml"]!);
      expect(xml).toContain(`<v>${c.serial}</v>`);
    }
  });

  it.each(CASES.map((c) => [c.what, c] as const))("stored formula result: %s", (_what, c) => {
    const read: Any = Agent.read(write({ value: null, formula: "B1", computedValue: c.write, format: { formatCode: c.code } }));
    expect(a1(read).computedValue).toEqual(c.read);
    expect((Agent.read(Agent.toBytes(read)) as Any).sheets).toEqual(read.sheets);
  });

  it.each(ODS.map((c) => [c.what, c] as const))(".ods: %s", (_what, c) => {
    const read: Any = Agent.read(
      odsPackage(
        `<table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1" ${c.attrs}><text:p>x</text:p></table:table-cell></table:table-row></table:table>`,
        `${c.style}<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>`,
      ),
    );
    expect(a1(read)).toEqual({ value: c.read, format: c.format });
    expect(Agent.validate(read)).toEqual([]);
    // Saved as xlsx it says the same thing.
    expect(a1(Agent.read(Agent.toBytes(read)))).toEqual(a1(read));
  });

  it("writes a date in the reader's own layout as Excel's own format", () => {
    const styles = new TextDecoder().decode(
      unzipSync(write({ value: "2024-05-05", format: { displayFormat: "date", builtinFormat: 14 } }))["xl/styles.xml"]!,
    );
    expect(styles).toContain('<xf numFmtId="14"');
    expect(styles).not.toContain("<numFmt ");
  });

  it.each([3, "14", null, true])("refuses the builtinFormat %j", (id) => {
    const errors = Agent.validate({ sheets: [{ name: "S", cells: { A1: { value: 1, format: { builtinFormat: id } } } }] } as Any);
    expect(errors.map((e) => e.path)).toEqual(["sheets[0].cells.A1.format.builtinFormat"]);
  });
});
