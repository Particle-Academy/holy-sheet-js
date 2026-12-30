import { describe, expect, it } from "vitest";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { Agent, unzipSync, zipSync } from "../src";
import { NumFmtParser } from "../src/reader/format/num-fmt-parser";
import { odsPackage } from "./ods-fixtures";

/**
 * A number format in a file is read back as what the file shows. An amount whose
 * currency the reader could not name used to come back as a currency with no
 * name, which every consumer shows as US dollars.
 *
 * Driven by the PHP repo's tests/fixtures/num-fmt/cases.json, which all three
 * engines run. Missing is an error, never a skip.
 */
const FILE = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "num-fmt", "cases.json")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "num-fmt", "cases.json");
if (!existsSync(FILE)) {
  throw new Error(`num-fmt cases not found at ${FILE}; check out the PHP holy-sheet repo beside this one or set HOLY_SHEET_PHP_SRC.`);
}

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const CASES: { cases: Any[]; ods: Any[] } = JSON.parse(readFileSync(FILE, "utf8"));
const dec = new TextDecoder();

const write = (format: Any): Uint8Array =>
  Agent.toBytes({ sheets: [{ name: "S", cells: { A1: { value: -1234.5, format } } }] } as Any);

function codesOf(bytes: Uint8Array): string[] {
  const styles = dec.decode(unzipSync(bytes)["xl/styles.xml"]!);
  return [...styles.matchAll(/<numFmt numFmtId="\d+" formatCode="([^"]*)"/g)].map((m) =>
    m[1]!.replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&apos;/g, "'").replace(/&amp;/g, "&"),
  );
}

const a1 = (read: Any): Any => read.sheets[0].cells.A1;

describe("number formats read back as the file shows them", () => {
  it("has the shared cases", () => {
    expect(CASES.cases.length).toBeGreaterThan(110);
    expect(CASES.ods.length).toBeGreaterThan(10);
  });

  it.each(CASES.cases.map((c) => [c.code, c] as const))("%s", (code, c) => {
    const read: Any = Agent.read(write({ formatCode: code }));
    expect(a1(read).format).toEqual(c.format);
    expect(Agent.validate(read)).toEqual([]);
    const again = Agent.toBytes(read);
    expect(codesOf(again)).toEqual([c.rewrites]);
    expect((Agent.read(again) as Any).sheets).toEqual(read.sheets);
  });

  it.each(CASES.ods.map((c) => [c.what, c] as const))("ods: %s", (_what, c) => {
    const read: Any = Agent.read(
      odsPackage(
        `<table:table table:name="S"><table:table-row><table:table-cell table:style-name="ce1" ${c.attrs} office:value="7.5"><text:p>x</text:p></table:table-cell></table:table-row></table:table>`,
        `${c.style}<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N1"/>`,
      ),
    );
    expect(a1(read)).toEqual({ value: 7.5, format: c.format });
    expect(Agent.validate(read)).toEqual([]);
    expect(a1(Agent.read(Agent.toBytes(read))).format).toEqual(c.format);
  });

  const currencies = ["USD", "EUR", "GBP", "JPY", "CNY", "INR", "AUD", "CAD", "CHF", "KRW", "NZD", "SEK", "XAF", "BTC"];
  it.each(currencies.flatMap((c) => [0, 2, 3].map((d) => [c, d] as const)))("returns the %s it wrote with %i decimals", (currency, decimals) => {
    const format = { displayFormat: "currency", decimals, currency };
    expect(a1(Agent.read(write(format))).format).toEqual(format);
  });

  it("does not take a property of every object for a sign", () => {
    expect(NumFmtParser.parse('"constructor"#,##0')).toBeNull();
    expect(NumFmtParser.currencyOf('"constructor"#,##0')).toBeNull();
  });

  it("leaves out a code longer than a format code can be, so what it returns validates", () => {
    // The validator refuses to write one, so the file is made by hand.
    const parts = unzipSync(write({ formatCode: '0.0"LONG"' }));
    const enc = new TextEncoder();
    const bytes = zipSync(
      Object.entries(parts).map(([name, data]) => ({
        name,
        data: name === "xl/styles.xml" ? enc.encode(dec.decode(data).replace("LONG", "k".repeat(300))) : data,
      })),
    );
    const read = Agent.read(bytes);
    expect(a1(read)).toEqual({ value: -1234.5 });
    expect(Agent.validate(read as Any)).toEqual([]);
  });

  it.each(["", 12, null, "0".repeat(256), "€".repeat(86)])("refuses to write the format code %j", (formatCode) => {
    const errors = Agent.validate({ sheets: [{ name: "S", cells: { A1: { value: 1, format: { formatCode } } } }] } as Any);
    expect(errors.map((e: Any) => e.path)).toEqual(["sheets[0].cells.A1.format.formatCode"]);
  });

  it.each(["[", '"', "\\", "[$", '"NZD ', "0.", "#,##0", "[$-", ";-", "\u00A0", '"$"', "[$]"])(
    "reads a hostile code of %j repeated in linear time",
    (unit) => {
      const code = unit.repeat(100_000);
      const start = performance.now();
      NumFmtParser.parse(code);
      NumFmtParser.currencyOf(code);
      expect(performance.now() - start).toBeLessThan(2000);
    },
  );
});
