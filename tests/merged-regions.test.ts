import { describe, expect, it } from "vitest";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Agent, SchemaException, unzipSync, zipSync } from "../src";

// One hand-written contract shared with the PHP and Python suites. Missing is an error.
const fixture = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests/fixtures/merged-regions/cases.json")
  : join(__dirname, "../../holy-sheet/tests/fixtures/merged-regions/cases.json");
const cases = JSON.parse(readFileSync(fixture, "utf8")).cases;
if (cases.length !== 40) throw new Error("The shared merged-region inventory changed.");
type Case = { what: string; schema: any; errors: any[] };

describe("merged regions", () => {
  it.each(cases.map((c: Case) => [c.what, c] as const))("findings and conservative repair: %s", (_what, c) => {
    expect(Agent.validate(c.schema)).toStrictEqual(c.errors);
    expect(Agent.validateAndRepair(c.schema)).toStrictEqual({ schema: c.schema, repairs: [], errors: c.errors });
  });

  it.each(cases.filter((c: Case) => c.errors.length).map((c: Case) => [c.what, c] as const))("write gate: %s", async (_what, c) => {
    const dir = mkdtempSync(join(tmpdir(), "merge-"));
    const path = join(dir, "existing.xlsx");
    writeFileSync(path, "keep existing file");
    try {
      for (const write of [() => Agent.toBytes(c.schema), () => Agent.write(c.schema, path)]) {
        let caught: unknown = null;
        try { await write(); } catch (error) { caught = error; }
        expect(caught).toBeInstanceOf(SchemaException);
        expect((caught as SchemaException).getErrors()).toStrictEqual(c.errors);
      }
      expect(readFileSync(path, "utf8")).toBe("keep existing file");
    } finally { rmSync(dir, { recursive: true, force: true }); }
  });

  it.each(cases.filter((c: Case) => !c.errors.length).map((c: Case) => [c.what, c] as const))("reader round trip: %s", (_what, c) => {
    const read: any = Agent.read(Agent.toBytes(c.schema));
    const merges = c.schema.sheets[1].mergedRegions;
    const expected = Array.isArray(merges) ? merges : [];
    expect(Agent.validate(read)).toEqual([]);
    expect(read.sheets[1].mergedRegions ?? []).toStrictEqual(expected);
    const again: any = Agent.read(Agent.toBytes(read));
    expect(Agent.validate(again)).toEqual([]);
    expect(again.sheets[1].mergedRegions ?? []).toStrictEqual(expected);
  });

  it("does not return malformed merge addresses from an external file", () => {
    const parts = unzipSync(Agent.toBytes({ sheets: [{ name: "S", cells: { A1: "Heading" } }] }));
    const name = "xl/worksheets/sheet1.xml";
    const merges = '<mergeCells count="3"><mergeCell ref="A1:D1"/><mergeCell ref="zz:D2"/><mergeCell ref="A0:D3"/></mergeCells>';
    parts[name] = new TextEncoder().encode(new TextDecoder().decode(parts[name]).replace("</worksheet>", merges + "</worksheet>"));
    const read: any = Agent.read(zipSync(Object.entries(parts).map(([name, data]) => ({ name, data }))));
    expect(read.sheets[0].mergedRegions).toStrictEqual([{ start: "A1", end: "D1" }]);
    expect(Agent.validate(read)).toEqual([]);
    expect(Agent.validate(Agent.read(Agent.toBytes(read)))).toEqual([]);
  });
});
