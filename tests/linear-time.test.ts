import { describe, it, expect } from "vitest";
import { readAddress } from "../src/reader/read-limits";
import { phpTrim, xmlTrim } from "../src/util";
import { phpTrim as odsTrim } from "../src/reader/ods/ns";
import { phpTrim as opsTrim } from "../src/ops/php";
import { Agent, Inference, unzipSync, zipSync } from "../src";

/**
 * Text from a file or from an app must not take time that grows with the square
 * of its length. At this length the patterns these replaced took over a minute;
 * a pass over the text takes about a millisecond.
 */
const LONG = 250_000;

function within(limitMs: number, work: () => void): void {
  const start = performance.now();
  work();
  expect(performance.now() - start).toBeLessThan(limitMs);
}

describe("work that grows with the text, not with its square", () => {
  it("reads an address with a long run of spaces inside", () => {
    within(2000, () => expect(readAddress("A" + " ".repeat(LONG) + "1")).toBeNull());
  });

  it.each([["util", phpTrim], ["ods", odsTrim], ["ops", opsTrim], ["xml", xmlTrim]])("trims a long run of spaces inside (%s)", (_, trim) => {
    const text = "a" + " ".repeat(LONG) + "b";
    within(2000, () => expect(trim(" " + text + "\n")).toBe(text));
  });

  it.each([
    ["cell address", "xl/worksheets/sheet1.xml", "</sheetData>", `<row r="9"><c r="A${" ".repeat(LONG)}9"><v>1</v></c></row></sheetData>`],
    ["dropdown rule", "xl/worksheets/sheet1.xml", "</worksheet>", `<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>"a${" ".repeat(LONG)}b"</formula1></dataValidation></dataValidations></worksheet>`],
    ["defined name", "xl/workbook.xml", "</sheets>", `</sheets><definedNames><definedName name="Rate">One!${" ".repeat(LONG)}$A$1</definedName></definedNames>`],
    ["active tab", "xl/workbook.xml", "<sheets>", `<bookViews><workbookView activeTab="0${" ".repeat(LONG)}1"/></bookViews><sheets>`],
    ["number format", "xl/styles.xml", "<fonts", `<numFmts count="1"><numFmt numFmtId="190" formatCode="0 &quot;a${" ".repeat(LONG)}b&quot;"/></numFmts><fonts`],
  ])("reads a workbook whose %s holds a long run of spaces", (_, part, at, xml) => {
    const parts = unzipSync(Agent.toBytes({ sheets: [{ name: "One", rows: [["x"]] }] } as never));
    const before = new TextDecoder().decode(parts[part]!);
    expect(before.split(at).length).toBe(2);
    parts[part] = new TextEncoder().encode(before.replace(at, () => xml));
    const bytes = zipSync(Object.entries(parts).map(([name, data]) => ({ name, data })));
    within(3000, () => {
      try {
        Agent.read(bytes);
      } catch (e) {
        // A refusal by name is as good as an answer; hanging is not.
        expect(e).toBeInstanceOf(Error);
      }
    });
  });

  it("counts the decimals of a column with a long run of zeros", () => {
    const value = "1." + "0".repeat(LONG) + "1";
    within(2000, () => expect(Inference.detect([value], "price", {})).toMatchObject({ type: "currency" }));
  });
});

describe("xmlTrim keeps XML's set", () => {
  it.each([
    [" \t\n\r", ""],
    [" a b ", "a b"],
    ["\x0B a\0", "\x0B a\0"],
    ["\u00A0a\u00A0", "\u00A0a\u00A0"],
  ])("%j", (input, output) => {
    expect(xmlTrim(input)).toBe(output);
  });
});

describe("phpTrim keeps PHP's set", () => {
  it.each([
    ["", ""],
    [" \t\n\r\0\x0B", ""],
    [" a b ", "a b"],
    ["\f a \f", "\f a \f"],
    ["\u00A0a\u00A0", "\u00A0a\u00A0"],
    ["\u2003a", "\u2003a"],
    ["a", "a"],
  ])("%j", (input, output) => {
    expect(phpTrim(input)).toBe(output);
  });
});
