import { describe, expect, it } from "vitest";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { Agent, ReadLimitExceeded, unzipSync, zipSync } from "../src";

/**
 * Data validations come back from read() in the shape the writer takes. Driven
 * by the PHP repo's tests/fixtures/data-validations/cases.json, which all three
 * engines run. Missing is an error, never a skip.
 */
const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "data-validations", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "data-validations", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`data-validations cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const CASES: { cases: Any[]; limits: Any[] } = JSON.parse(readFileSync(FILE, "utf8"));

function file(c: Any): Uint8Array {
  const parts = unzipSync(Agent.toBytes({ sheets: [{ name: "My sheet", cells: { A1: { value: "Kind" } } }, { name: "Lists", cells: { A1: { value: "x" } } }] } as Any));
  const edit = (name: string, change: (xml: string) => string): void => {
    parts[name] = new TextEncoder().encode(change(new TextDecoder().decode(parts[name]!)));
  };
  const rules: string[] = c.validations ?? [];
  const xml = (rules.length === 0 ? "" : `<dataValidations count="${rules.length}">${rules.join("")}</dataValidations>`) + (c.ext ?? "");
  edit("xl/worksheets/sheet1.xml", (s) => {
    expect(s.split("</worksheet>").length).toBe(2);
    return s.replace("</worksheet>", () => xml + "</worksheet>");
  });
  edit("xl/workbook.xml", (s) => {
    let out = s;
    if (c.definedNames) out = out.replace("</sheets>", () => `</sheets><definedNames>${c.definedNames}</definedNames>`);
    if (c.date1904) out = out.replace("<sheets>", '<workbookPr date1904="1"/><sheets>');
    return out;
  });
  return zipSync(Object.entries(parts).map(([name, data]) => ({ name, data })));
}

describe("reading data validations", () => {
  it.each(CASES.cases.map((c) => [c.what, c] as const))("%s", (_what, c) => {
    const read: Any = Agent.read(file(c));
    expect(read.sheets[0].dataValidations ?? []).toStrictEqual(c.reads);
    expect("dataValidations" in read.sheets[0]).toBe(c.reads.length > 0);
    expect("dataValidations" in read.sheets[1]).toBe(false);
    expect(Agent.validate(read)).toEqual([]);
    if (!c.once) expect((Agent.read(Agent.toBytes(read)) as Any).sheets[0].dataValidations ?? []).toStrictEqual(c.reads);
  });

  it.each(CASES.limits.map((c) => [c.what, c] as const))("limit: %s", (_what, c) => {
    const bytes = file(c);
    if (!c.refused) {
      expect((Agent.read(bytes, { limits: c.limits }) as Any).sheets[0].dataValidations).toStrictEqual(c.reads);
      return;
    }
    let refused: Any = null;
    try {
      Agent.read(bytes, { limits: c.limits });
    } catch (e) {
      refused = e;
    }
    expect(refused).toBeInstanceOf(ReadLimitExceeded);
    const { reason, limit, max, actual, message } = refused;
    expect({ reason, limit, max, actual, message }).toEqual(c.refused);
  });

  it("leaves out a list on a sheet that is not being read", () => {
    const rule = (sqref: string, f: string): string => `<dataValidation type="list" sqref="${sqref}" showErrorMessage="1"><formula1>${f}</formula1></dataValidation>`;
    const read: Any = Agent.read(file({ validations: [rule("A2", "Lists!$A$1:$A$3"), rule("A3", "$C$1")] }), { sheet: "My sheet" });
    expect(read.sheets[0].dataValidations.map((r: Any) => r.range)).toEqual(["A3"]);
    expect(Agent.validate(read)).toEqual([]);
  });

  it("keeps a line break in a message it writes", () => {
    const rule = { range: "A2", type: "list", values: ["x"], prompt: { text: "One\nTwo _x000a_\tThree" } };
    const read: Any = Agent.read(Agent.toBytes({ sheets: [{ name: "S", cells: { A1: { value: "x" } }, dataValidations: [rule] }] } as Any));
    expect(read.sheets[0].dataValidations).toEqual([rule]);
  });

  it.each([
    ["cells", `sqref="${"A1 ".repeat(500000)}"`, '"x"'],
    ["one long cell", `sqref="${"A".repeat(1000000)}1"`, '"x"'],
    ["spaces", `sqref="${" ".repeat(1000000)}"`, '"x"'],
    ["choices", 'sqref="A1"', `"${"a,".repeat(300000)}"`],
    ["quotes", 'sqref="A1"', '"'.repeat(1000001)],
    ["digits", 'sqref="A1"', "9".repeat(1000000)],
    ["marks", 'sqref="A1"', "$A$1:".repeat(300000)],
    ["message", `sqref="A1" error="${"_x000".repeat(300000)}"`, "NOPE()"],
  ])("is not slowed by a hostile rule: %s", (_what, attributes, formula) => {
    const bytes = file({ validations: [`<dataValidation type="list" ${attributes}><formula1>${formula}</formula1></dataValidation>`] });
    const started = performance.now();
    try {
      expect("dataValidations" in (Agent.read(bytes, { limits: { maxCompressionRatio: 100000 } }) as Any).sheets[0]).toBe(false);
    } catch (e) {
      expect(e).toBeInstanceOf(ReadLimitExceeded);
      expect((e as ReadLimitExceeded).limit).toBe("maxDataValidations");
    }
    expect(performance.now() - started).toBeLessThan(5000);
  }, 20000);
});
