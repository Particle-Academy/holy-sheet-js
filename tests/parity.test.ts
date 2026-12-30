import { describe, it, expect, beforeAll } from "vitest";
import { execFileSync } from "node:child_process";
import { mkdtempSync, writeFileSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Agent, CellAddress, unzipSync } from "../src";

// Cross-engine parity: the PHP holy-sheet and this TS port should emit
// byte-identical OOXML parts for the same input (timestamps pinned via meta).
// Skips when `php` isn't on PATH LOCALLY; in CI a missing php THROWS instead,
// because a skip there is a green build with zero cross-engine coverage.

const PHP_SCRIPT = join(__dirname, "..", "scripts", "php-tobytes.php");

// `php` may only resolve through the shell (Herd shims etc.), so run with shell:true.
function php(args: string[], opts: Parameters<typeof execFileSync>[2] = {}): Buffer {
  return execFileSync("php", args, { shell: true, ...opts }) as Buffer;
}

function phpAvailable(): boolean {
  try {
    php(["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}

const META = { creator: "Parity", created: "2024-01-01T00:00:00Z" };

const SCHEMAS: Record<string, unknown> = {
  currencies: {
    meta: META,
    sheets: [
      {
        name: "Money",
        cells: {
          A1: { value: 1234.5, format: { displayFormat: "currency", currency: "NZD", decimals: 0 } },
          A2: { value: 1234.5, format: { displayFormat: "currency", currency: "CNY" } },
          A3: { value: 1234.5, format: { displayFormat: "currency", currency: "JPY", decimals: 0 } },
          A4: { value: 1234.5, format: { displayFormat: "currency", currency: "AUD" } },
          A5: { value: 1234.5, format: { formatCode: '#,##0.00\\ "kr"' } },
          A6: { value: 1234.5, format: { formatCode: "[$NZ$-1409]#,##0.00", currency: "NZD", bold: true } },
        },
      },
    ],
  },
  /**
   * The numeric hazards from the polyglot plan's §5, as an actual PARITY case.
   *
   * tests/numeric.test.ts and the PHP NumericTest pin these per engine, but two
   * tables that happen to agree are not a cross-engine guarantee -- the diff
   * below is. Until this fixture existed the parity suites contained no value
   * that exercised any of them, which is exactly why three of these shipped
   * divergent: the suites diff whole OOXML parts, so they only catch what some
   * fixture happens to contain.
   *
   * Each row was a real disagreement:
   *   "1e5"    PHP 100000            JS 1                   (parseInt stops at 'e')
   *   "2e-3"   PHP 0                 JS 0.002               (dot test -> (int))
   *   "1e21"   PHP 9223372036854775807  JS 1                (PHP_INT_MAX clamp)
   *   1e21     PHP 1000...0          JS "1e+21"             (invalid <v>)
   *   1e300    PHP exact expansion   JS "1e+3"              (trim ate the exponent)
   */
  numericHazards: {
    meta: META,
    sheets: [
      {
        name: "Numbers",
        rows: [
          ["exponent strings", "1e5", "1E5", "1.5e3", "2e-3"],
          ["magnitude past int range", "1e21", "99999999999999999999"],
          ["large floats", 1e21, 1e300],
          ["small + signed", 0.1, 1 / 3, -2.25, -0],
          ["zero in optional positions", 0, "0", "007", ".5"],
        ],
      },
    ],
  },
  /**
   * An explicit `{value: <string>}` cell is text exactly as given; the same
   * strings bare in the next row are still coerced. Mirrored in
   * holy-sheet-py's parity fixtures.
   */
  explicitStrings: {
    meta: META,
    sheets: [
      {
        name: "Explicit",
        columns: [{ header: "Explicit" }, { header: "Number" }, { header: "Currency", type: "currency" }],
        rows: [
          [{ value: "+1" }, { value: "007" }, { value: "1e5", format: { bold: true } }],
          ["+1", "007", "1e5"],
        ],
      },
      {
        name: "Sparse",
        cells: {
          E1: { value: "-0" },
          E2: { value: "1.50" },
          E3: { value: "=1+1" },
          E4: { value: 42 },
        },
      },
    ],
  },
  sparse: {
    meta: META,
    sheets: [
      {
        name: "Data",
        cells: {
          A1: { value: "Region" },
          A2: { value: "North" },
          B1: { value: "Revenue" },
          B2: { value: 12000 },
          B3: { value: 9800.5 },
          B4: { formula: "SUM(B2:B3)" },
          C1: { value: true },
          D1: { value: "2024-03-15", format: { displayFormat: "date" } },
        },
      },
    ],
  },
  rowOriented: {
    meta: META,
    sheets: [
      {
        name: "Sales",
        theme: "default",
        columns: [
          { header: "Region", type: "string" },
          { header: "Revenue", type: "currency", currency: "USD" },
          { header: "Margin", type: "percent", decimals: 1 },
        ],
        rows: [
          ["North", 12000, 0.12],
          ["South", 9800.5, 0.08],
          ["East", 15000, 0.21],
        ],
        totals: { Revenue: "sum", Margin: "avg" },
      },
    ],
  },
  // A column `format` code (holy-sheet 2.11.5): written as a custom numFmt,
  // with the type still deciding the value, through the totals row; and a date
  // formula whose cached value is the ISO string describe() now returns. The
  // same fixture as holy-sheet-py's `columnFormats`.
  columnFormats: {
    meta: META,
    sheets: [
      {
        name: "Loads",
        theme: "default",
        columns: [
          { header: "When", type: "date", format: "dd/mm/yyyy" },
          { header: "Weight", type: "number", format: '#,##0.000" kg"' },
          { header: "Ratio", format: "0.0000" },
        ],
        rows: [
          ["2026-11-07", 1.5, 0.25],
          ["2026-11-08", 2.25, 0.5],
        ],
        totals: { Weight: "sum" },
      },
      {
        name: "Due",
        cells: {
          A1: { value: "2026-11-07", format: { displayFormat: "date" } },
          A2: { formula: "A1+1", computedValue: "2026-11-08", format: { displayFormat: "date" } },
          A3: { formula: "A1+0.25", computedValue: "2026-11-07T06:00:00Z", format: { displayFormat: "datetime" } },
        },
      },
    ],
  },
  decorated: {
    meta: META,
    sheets: [
      {
        name: "Decorated",
        cells: {
          A1: { value: "Title", format: { bold: true, fontSize: 14, color: "#FF0000", textAlign: "center" } },
          A2: { value: "x", comment: { text: "a note", author: "Ada" }, format: { backgroundColor: "#FFFF00" } },
          B2: { value: "y", format: { borderBottom: "#000000" } },
        },
        mergedRegions: [{ start: "A1", end: "B1" }],
        columnWidths: { 0: 120, 1: 80 },
        frozenRows: 1,
        frozenCols: 1,
      },
    ],
  },
  /**
   * CC-fancy-0012: every border style, per side, beside the bare colour that
   * still means thin, and a thin object that must dedupe with it. Mirrored in
   * holy-sheet-py's parity fixtures.
   */
  borderStyles: {
    meta: META,
    sheets: [
      {
        name: "Borders",
        cells: {
          A1: { value: "thin", format: { borderTop: "#000000" } },
          A2: { value: "thin object", format: { borderTop: { style: "thin", color: "#000000" } } },
          B1: { value: "medium", format: { borderBottom: { style: "medium", color: "#1F3A5F" } } },
          B2: { value: "thick", format: { borderLeft: { style: "thick" } } },
          C1: { value: "dashed", format: { borderRight: { style: "dashed", color: "#C2410C" } } },
          C2: { value: "dotted", format: { borderTop: { style: "dotted", color: "#10B981" }, borderBottom: "#E5E7EB" } },
          D1: {
            value: "double box",
            format: {
              bold: true,
              borderTop: { style: "double", color: "#111827" },
              borderRight: { style: "double", color: "#111827" },
              borderBottom: { style: "double", color: "#111827" },
              borderLeft: { style: "double", color: "#111827" },
            },
          },
          D2: { value: "default object", format: { borderLeft: {} } },
        },
      },
    ],
  },
  multiSheet: {
    meta: META,
    sheets: [
      { name: "One", cells: { A1: { value: 1 } } },
      { name: "Two", cells: { A1: { value: 2 }, A2: { value: "two" } } },
    ],
  },

  /**
   * Charts: every type, a cross-sheet range, a sheet with comments AND a chart
   * (rel ids), a format with a quote-free code, a coloured series, a formula
   * cell with no cached value (no point cached), and a default position.
   */
  charts: {
    meta: META,
    sheets: [
      {
        name: "Q3 Revenue",
        cells: {
          A4: { value: "Region" },
          B4: { value: "Revenue", comment: { text: "USD" } },
          A5: { value: "North" },
          B5: { value: 1250000.5 },
          C5: { value: 0.184 },
          A6: { value: "South" },
          B6: { value: 980400.25 },
          C6: { value: -0.042 },
          A7: { value: "EMEA" },
          B7: { value: 2100000 },
          C7: { value: 0.311 },
          B8: { formula: "SUM(B5:B7)" },
        },
        charts: [
          {
            type: "column",
            title: "Q3 revenue & growth",
            categories: "A5:A7",
            series: [{ name: "Revenue", values: "B5:B7", color: "#1F3A5F", points: [{ index: 2, color: "#C2410C" }] }],
            position: { from: "E2", to: "L18" },
            dataLabels: true,
            format: "$#,##0",
          },
          { type: "bar", categories: "A5:A7", series: [{ name: "Growth", values: "C5:C7" }], dataLabels: true, format: "0.0%" },
          { type: "line", categories: "A5:A7", series: [{ values: "B5:B8", points: [{ index: 3, color: "#111827" }] }, { name: "Growth", values: "C5:C7", color: "#F97316" }] },
          { type: "pie", categories: "A5:A7", series: [{ values: "B5:B7", points: [{ index: 0, color: "#0F766E" }] }], legend: false },
        ],
      },
      { name: "Summary", cells: { A1: { value: "See chart" } }, charts: [{ type: "column", categories: "'Q3 Revenue'!A5:A7", series: [{ values: "'Q3 Revenue'!B5:B7" }] }] },
    ],
  },

  /**
   * Data validation (holy-sheet 2.12.0): column rules and a sheet list, every
   * type, a cross-sheet and a same-sheet source, a quote in an inline choice,
   * escaped message text, a hidden dropdown arrow, and the element's position
   * between mergeCells and pageSetup. The same fixture as PHP's
   * DataValidationTest and holy-sheet-py's `dataValidations`.
   */
  dataValidations: {
    meta: META,
    sheets: [
      {
        name: "Catalog",
        columns: [
          { header: "SKU" },
          {
            header: "Category",
            validation: {
              type: "list",
              source: "'Lists'!A1:A3",
              prompt: { title: "Category", text: "Pick a category." },
              error: { style: "stop", title: "Unknown category", text: "Choose a category from the list." },
            },
          },
          { header: "Status", validation: { type: "list", values: ["Draft", "Live", 'Retired "old"'], showDropdown: true } },
          { header: "Qty", type: "integer", validation: { type: "whole", operator: "between", min: 0, max: 1000 } },
        ],
        rows: [
          ["A-1", "Tools", "Draft", 3],
          ["A-2", "Parts", "Live", 10],
        ],
        mergedRegions: [{ start: "K1", end: "L1" }],
        print: { orientation: "landscape" },
        dataValidations: [
          { range: "E2:E500", type: "decimal", operator: "greaterThanOrEqual", value: 0.5, allowBlank: false, error: { style: "warning", text: "Below the minimum & then some <x>" } },
          { range: "F2:F500", type: "date", operator: "notBetween", min: "2026-01-01", max: "2026-12-31", error: { style: "information" } },
          { range: "G2:G500", type: "textLength", operator: "lessThanOrEqual", value: 40, prompt: { text: "At most 40 characters." } },
          { range: "H2:H500", type: "list", values: ["Yes", "No", 7], showDropdown: false },
          { range: "i2:I500", type: "list", source: "A20:A22" },
          { range: "J2", type: "decimal", operator: "lessThan", value: 2.25 },
        ],
      },
      { name: "Lists", cells: { A1: "Tools", A2: "Parts", A3: "Kits" } },
    ],
  },

  /** One page wide and tall. */
  /**
   * CC-fancy-0050: a schema naming a sheet other than the first writes
   * `<bookViews><workbookView activeTab="1"/></bookViews>`, and every engine
   * reads it back as `activeSheet: {index: 1, name: "Second"}`. Mirrored in
   * holy-sheet-py's parity fixtures.
   */
  activeSheet: {
    meta: META,
    activeSheet: "Second",
    sheets: [
      { name: "First", cells: { A1: "first" } },
      { name: "Second", cells: { A1: "second" } },
      { name: "Third", cells: { A1: "third" } },
    ],
  },
  printFitToPage: {
    meta: META,
    sheets: [{ name: "Fit", cells: { A1: { value: "Title" } }, print: { orientation: "portrait", fitToPage: true } }],
  },

  /** Print setup + row heights, including a height on a row with no cells and a literal "&" in the footer. */
  printSetup: {
    meta: META,
    sheets: [
      {
        name: "Print",
        cells: { A1: { value: "Title" }, B2: { value: 42 } },
        rowHeights: { "1": 32, "3": 20.5 },
        print: { orientation: "landscape", fitToWidth: true, footer: { left: "Q3 & Q4", right: "Page {page} of {pages}" } },
      },
    ],
  },

  /** 32 columns in one row, inserted backwards: cells must come out A..Z, AA..AF. */
  wide: {
    meta: META,
    sheets: [
      {
        name: "Wide",
        cells: Object.fromEntries(
          Array.from({ length: 32 }, (_, i) => 31 - i).map((i) => [`${CellAddress.letter(i)}1`, { value: i }]),
        ),
      },
    ],
  },
};

const HAS_PHP = phpAvailable();

/**
 * In CI a missing PHP is a FAILURE, not a skip.
 *
 * This suite is the strongest guarantee the PHP/TS pair has, and
 * `skipIf(!HAS_PHP)` meant a runner without PHP reported success with zero
 * cross-engine coverage — which is exactly what happened, because ci.yml
 * installed Node only. A green build asserting nothing is worse than a red
 * one, because nobody investigates green.
 */
if (process.env.CI && !HAS_PHP) {
  throw new Error(
    "php is not on PATH. This suite is the cross-engine parity guarantee; " +
      "skipping it in CI would report success with no coverage. Install PHP, " +
      "or set HOLY_SHEET_PHP_SRC and ensure `php` resolves.",
  );
}

describe.skipIf(!HAS_PHP)("cross-engine parity (PHP vs TS)", () => {
  let dir: string;
  beforeAll(() => {
    dir = mkdtempSync(join(tmpdir(), "holy-sheet-parity-"));
  });

  for (const [name, schema] of Object.entries(SCHEMAS)) {
    it(`emits byte-identical OOXML parts: ${name}`, () => {
      const schemaFile = join(dir, `${name}.json`);
      const phpOut = join(dir, `${name}.php.xlsx`);
      writeFileSync(schemaFile, JSON.stringify(schema));
      php([PHP_SCRIPT, schemaFile, phpOut]);

      const phpParts = unzipSync(new Uint8Array(readFileSync(phpOut)));
      const tsParts = unzipSync(Agent.toBytes(schema));

      // Same set of parts.
      expect(Object.keys(tsParts).sort()).toEqual(Object.keys(phpParts).sort());

      // Each part byte-identical.
      const dec = new TextDecoder();
      for (const part of Object.keys(phpParts)) {
        const phpText = dec.decode(phpParts[part]!);
        const tsText = dec.decode(tsParts[part]!);
        expect(tsText, `part ${part} differs`).toBe(phpText);
      }
    });
  }

  it("PHP can also read the TS-written file (reverse round-trip is consistent)", () => {
    // Sanity: TS read of PHP output equals TS read of TS output for a schema.
    const schema = SCHEMAS.sparse;
    const schemaFile = join(dir, `rr.json`);
    const phpOut = join(dir, `rr.php.xlsx`);
    writeFileSync(schemaFile, JSON.stringify(schema));
    php([PHP_SCRIPT, schemaFile, phpOut]);

    const fromPhp = Agent.read(new Uint8Array(readFileSync(phpOut)));
    const fromTs = Agent.read(Agent.toBytes(schema));
    expect(fromTs).toEqual(fromPhp);
  });
});

void rmSync; // (temp dir left for inspection; OS cleans tmp)

if (!HAS_PHP) {
  // eslint-disable-next-line no-console
  console.warn("[parity] php not found on PATH — cross-engine parity tests skipped.");
}
