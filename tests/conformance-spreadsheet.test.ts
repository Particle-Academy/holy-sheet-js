import { formatSummary, listSuites, loadSuite, runTable, type ConformanceCase } from "@particle-academy/fancy-conformance";
import { expect, it } from "vitest";

import { Agent, unzipSync } from "../src";

/**
 * The `spreadsheet/*` suites of fancy-conformance: what a file says is what
 * read() returns, and what is written again. PHP and Python run the same rows.
 * The pinned version is asserted in conformance.test.ts.
 */

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any -- rows are JSON

const SUITES: Record<string, number> = {
  "spreadsheet/number-format": 53,
  "spreadsheet/date-value": 32,
  "spreadsheet/formula-result": 11,
  "spreadsheet/round-trip": 49,
  "spreadsheet/from-csv": 31,
  "spreadsheet/open-csv": 27,
};

const write = (cell: Any): Uint8Array => Agent.toBytes({ sheets: [{ name: "S", cells: { A1: cell } }] } as Any);
const part = (bytes: Uint8Array, name: string): string => new TextDecoder().decode(unzipSync(bytes)[name]!);

/** A1 as read, and valid. */
function readA1(bytes: Uint8Array): Any {
  const read: Any = Agent.read(bytes);
  expect(Agent.validate(read)).toEqual([]);
  return read.sheets[0].cells.A1;
}

const unescape = (s: string): string =>
  s.replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&apos;/g, "'").replace(/&amp;/g, "&");

function run(c: ConformanceCase): unknown {
  const i = c.input as Any;
  switch (c.fn) {
    case "readFormat": {
      const cell = readA1(write({ value: -1234.5, format: { formatCode: i.code } }));
      const codes = [...part(write(cell), "xl/styles.xml").matchAll(/<numFmt numFmtId="\d+" formatCode="([^"]*)"/g)];
      return { format: cell.format, rewrites: codes.map((m) => unescape(m[1]!)).join("|") };
    }
    case "readDate":
      return readA1(write({ value: i.value, format: { formatCode: i.code } }));
    case "writeDate":
      return /<v>([^<]*)<\/v>/.exec(part(write(i), "xl/worksheets/sheet1.xml"))?.[1];
    case "storeResult": {
      const bytes = write({ value: null, formula: "B1", computedValue: i.value });
      const type = /<c r="A1"(?: t="([^"]*)")?>/.exec(part(bytes, "xl/worksheets/sheet1.xml"))?.[1] ?? "";
      return { type, value: readA1(bytes).computedValue };
    }
    case "roundTrip": {
      const { format, ...cell } = readA1(write(i.cell));
      const { displayFormat, ...rest } = format ?? {};
      const kept = displayFormat === undefined || displayFormat === "auto" ? rest : format;
      return Object.keys(kept).length > 0 ? { ...cell, format: kept } : cell;
    }
    case "fromCsv": {
      const { columns, rows } = (Agent.fromCsv(i.csv, i.options) as Any).sheets[0];
      return { columns, rows };
    }
    case "openCsv": {
      const { cells } = (Agent.read(Agent.toBytes(Agent.fromCsv(i.csv))) as Any).sheets[0];
      return Object.fromEntries(
        Object.entries<Any>(cells)
          .map(([address, cell]) => [address, cell.value])
          .filter(([, value]) => value !== null && value !== undefined && value !== ""),
      );
    }
  }
  throw new Error(`no runner for ${c.fn}`);
}

it("runs every spreadsheet suite that names this package", () => {
  const named = listSuites().filter(
    (id) =>
      id.startsWith("spreadsheet/") &&
      (loadSuite(id).manifest as Any).contract.implementations.some((i: Any) => i.package === "@particle-academy/holy-sheet"),
  );
  expect(named.sort()).toEqual(Object.keys(SUITES).sort());
});

it.each(Object.entries(SUITES))("agrees with %s", (suite, rows) => {
  const summary = runTable(suite, run, { language: "node" });
  console.info(`\n${formatSummary(summary)}`); // pass or fail: silence reads as coverage
  expect(summary.ok, formatSummary(summary)).toBe(true);
  expect([summary.passed, summary.skipped]).toEqual([rows, 0]);
});
