import { readFileSync } from "node:fs";

import {
  formatSummary,
  listSuites,
  loadSuite,
  runTable,
  suiteVersion,
  type ConformanceCase,
  type RunSummary,
} from "@particle-academy/fancy-conformance";
import { describe, expect, it } from "vitest";

import { Csv } from "../src";
import { formatFloat, numericStringToNumber } from "../src/util";

/**
 * The shared tables from fancy-conformance that this package implements, and by
 * name the ones it does not. PHP and Python run the same rows from the same
 * files. Read from the INSTALLED package, never a sibling checkout.
 */

/** Moved deliberately, with the range in package.json. A pin that follows disk asserts nothing. */
const PINNED_SUITE_VERSION = "0.69.0";

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any -- rows are JSON

const SUITES: Record<string, { rows: number; run: (c: ConformanceCase) => unknown }> = {
  "exchange/csv": { rows: 12, run: (c) => Csv.toCsv((c.input as Any).table, (c.input as Any).options) },
  "exchange/number-display": { rows: 44, run: display },
};

/** Suites whose manifest names this package, for parts of PHP's `Exchange` it has not ported. */
const PORTABLE = "portable content (PHP's Exchange namespace) is not ported; only its CSV writer is";
const NOT_IMPLEMENTED: Record<string, string> = {
  "exchange/content": PORTABLE,
  "exchange/from-holy-sheet": PORTABLE,
  "exchange/limits": PORTABLE,
  "exchange/policy": PORTABLE,
  "exchange/range": PORTABLE,
  "exchange/report-kinds": PORTABLE,
  "exchange/to-holy-sheet": PORTABLE,
};

/**
 * The number display is not a public function here. It is reachable through the
 * CSV writer's `display` option, so the rows are asked through that: one cell,
 * one line, unquoted again.
 */
function display(c: ConformanceCase): string {
  const { text } = Csv.toCsv({ rows: [{ cells: [c.input as Any] }] }, { display: true, escapeFormulas: false });
  const field = text.slice(0, -2);
  return field.startsWith('"') ? field.slice(1, -1).replaceAll('""', '"') : field;
}

function report(summary: RunSummary): void {
  console.info(`\n${formatSummary(summary)}`); // pass or fail: silence reads as coverage
}

it("runs the pinned suite version", () => {
  const pkg = JSON.parse(readFileSync(new URL("../package.json", import.meta.url), "utf8"));
  expect(pkg.devDependencies["@particle-academy/fancy-conformance"]).toBe(`^${PINNED_SUITE_VERSION}`);
  expect(suiteVersion()).toBe(PINNED_SUITE_VERSION);
});

it("accounts for every exchange suite that names this package", () => {
  const named = listSuites().filter(
    (id) =>
      id.startsWith("exchange/") &&
      (loadSuite(id).manifest as Any).contract.implementations.some(
        (i: Any) => i.language === "node" && i.package.startsWith("@particle-academy/holy-sheet"),
      ),
  );
  for (const [id, reason] of Object.entries(NOT_IMPLEMENTED)) {
    console.info(`SKIPPED ${id} (${loadSuite(id).cases.length} rows): ${reason}`);
  }
  expect(named.sort()).toEqual([...Object.keys(SUITES), ...Object.keys(NOT_IMPLEMENTED)].sort());
});

describe("agrees with", () => {
  for (const [suite, { rows, run }] of Object.entries(SUITES)) {
    it(suite, () => {
      const summary = runTable(suite, run, { language: "node" });
      report(summary);
      expect(summary.ok, formatSummary(summary)).toBe(true);
      expect(summary.passed).toBe(rows);
      expect(summary.skipped).toBe(0);
    });
  }

  it("shared/decimal, but for the rounding of money", () => {
    const fns = new Map(loadSuite("shared/decimal").cases.map((c) => [c.id, c.fn]));
    const all = runTable(
      "shared/decimal",
      (c) => {
        const value = (c.input as Any).value;
        if (c.fn === "formatFloat") return formatFloat(value);
        if (c.fn === "numericStringToNumber") return numericStringToNumber(value);
        throw new Error("not implemented");
      },
      { language: "node" },
    );
    // Relabelled here because the suite's own `skip` is per language, and
    // another Node package does round money.
    const results = all.results.map((r) =>
      fns.get(r.id) === "roundMoney"
        ? { id: r.id, title: r.title, status: "skip" as const, reason: "this package pays nothing out: it has no money rounding" }
        : r,
    );
    const count = (status: string) => results.filter((r) => r.status === status).length;
    const summary: RunSummary = {
      ...all,
      results,
      passed: count("pass"),
      failed: count("fail"),
      skipped: count("skip"),
      ok: count("fail") === 0,
    };
    report(summary);
    expect(summary.ok, formatSummary(summary)).toBe(true);
    expect([summary.passed, summary.skipped]).toEqual([12, 6]);
  });
});
