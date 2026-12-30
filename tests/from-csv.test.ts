import { describe, expect, it } from "vitest";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { Agent } from "../src";

/**
 * What a .csv field becomes. The cases are holy-sheet's
 * tests/fixtures/from-csv/cases.json, which all three engines run: a field is a
 * number only when writing it gives the field back.
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "from-csv", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "from-csv", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`from-csv cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}
const CASES: Any[] = JSON.parse(readFileSync(FILE, "utf8")).cases;

describe("the fields of a .csv", () => {
  it.each(CASES.map((c) => [c.what, c] as const))("%s", (_what, c) => {
    const schema: Any = Agent.fromCsv(c.csv, c.options ?? {});
    expect(schema.sheets[0].columns).toEqual(c.columns);
    expect(schema.sheets[0].rows).toEqual(c.rows);
    expect(Agent.validate(schema)).toEqual([]);

    const cells = (Agent.read(Agent.toBytes(schema)) as Any).sheets[0].cells;
    for (const [address, value] of Object.entries(c.cells ?? {})) {
      expect(cells[address].value).toBe(value);
      expect(cells[address].formula).toBeUndefined();
    }
  });
});

it("reads a long hostile field quickly", () => {
  const start = performance.now();
  for (const unit of ["1", "0", ".", "-", "1.0"]) Agent.fromCsv("v\n" + unit.repeat(200_000) + "x");
  expect(performance.now() - start).toBeLessThan(2000);
});
