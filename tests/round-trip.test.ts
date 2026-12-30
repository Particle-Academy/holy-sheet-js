import { describe, expect, it } from "vitest";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { Agent, unzipSync, zipSync } from "../src";
import { odsPackage } from "./ods-fixtures";

/**
 * What the writer writes, the reader reads: every cell field and format, and
 * every sheet field. Driven by the PHP repo's tests/fixtures/round-trip/cases.json,
 * which all three engines run and which says why for each thing that does not
 * come back. Missing is an error, never a skip.
 */
const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "round-trip", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "round-trip", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`round-trip cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const CASES: { cells: Any[]; sheets: Any[]; builtin: Any[] } = JSON.parse(readFileSync(FILE, "utf8"));

const write = (cell: Any): Uint8Array => Agent.toBytes({ sheets: [{ name: "S", cells: { A1: cell } }] } as Any);

function readCell(bytes: Uint8Array): Any {
  const read: Any = Agent.read(bytes);
  expect(Agent.validate(read)).toEqual([]);
  // A second pass changes nothing.
  expect((Agent.read(Agent.toBytes(read)) as Any).sheets).toEqual(read.sheets);
  const cell = structuredClone(read.sheets[0].cells.A1);
  if (cell?.format?.displayFormat === "auto") {
    delete cell.format.displayFormat;
    if (Object.keys(cell.format).length === 0) delete cell.format;
  }
  return cell;
}

describe("what the writer writes, the reader reads", () => {
  it.each(CASES.cells.map((c) => [c.what, c] as const))("cell: %s", (_what, c) => {
    expect(readCell(write(c.cell))).toEqual(c.reads);
  });

  it.each(CASES.sheets.map((c) => [c.what, c] as const))("sheet: %s", (_what, c) => {
    const cells = { A1: { value: "h" }, A2: { value: 1 }, B2: { value: 2 } };
    const read: Any = Agent.read(Agent.toBytes({ sheets: [{ name: "S", cells, ...c.sheet }] } as Any));
    const { name: _n, cells: _c, ...rest } = read.sheets[0];
    expect(rest).toEqual(c.reads);
    expect(Agent.validate(read)).toEqual([]);
  });

  it.each(CASES.builtin.map((c) => [c.id, c] as const))("built-in number format %i", (id, c) => {
    const parts = unzipSync(write({ value: 1234.5, format: { formatCode: '0.0"x"' } }));
    const styles = new TextDecoder().decode(parts["xl/styles.xml"]!);
    expect(styles.split('<xf numFmtId="164"').length).toBe(2);
    const bytes = zipSync(
      Object.entries(parts).map(([name, data]) => ({
        name,
        data: name === "xl/styles.xml" ? new TextEncoder().encode(styles.replace('<xf numFmtId="164"', `<xf numFmtId="${id}"`)) : data,
      })),
    );
    expect(readCell(bytes)).toEqual({ value: c.value ?? 1234.5, format: c.format });
  });

  it("does not take an unbounded number of decimal places from an .ods", () => {
    const read: Any = Agent.read(
      odsPackage(
        '<table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="7.5"><text:p>x</text:p></table:table-cell></table:table-row></table:table>',
        '<number:number-style style:name="N1"><number:number number:decimal-places="2000000000"/></number:number-style><style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>',
      ),
    );
    expect(read.sheets[0].cells.A1.format).toEqual({ formatCode: "0.0000000000" });
  });
});
