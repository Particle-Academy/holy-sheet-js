import { afterEach, expect, it, vi } from "vitest";
import { WorksheetParser } from "../src/reader/worksheet-parser";
import { ReadLimits } from "../src/reader/read-limits";
import { WorkbookSchema } from "../src/reader/workbook-schema";
import { Workbook } from "../src/workbook/workbook";
import * as xml from "../src/reader/xml";

function worksheet(body: string, large = false): string {
  return '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + body
    + (large ? ('<!--' + ' '.repeat(65529) + '-->').repeat(257) : '') + '</worksheet>';
}
function read(body: string, large = false) {
  return WorkbookSchema.fromWorkbook(new Workbook([WorksheetParser.parse(worksheet(body, large), "Data", [], {}, ["Shared"])]));
}
afterEach(() => vi.restoreAllMocks());

it.each(["cells", "rows"])("releases closed %s while parsing, rather than keeping the full row tree", (kind) => {
  const push = Array.prototype.push;
  let mostCells = 0, mostRows = 0, seen = 0;
  let root: ReturnType<typeof xml.parseWorksheet> = null;
  try {
    // Vitest itself records calls with push; observe directly and restore it
    // before assertions, so its own call tracking cannot recurse into the spy.
    Array.prototype.push = function (this: unknown[], ...items: unknown[]) {
      const result = push.apply(this, items);
      if ((this[0] as { name?: string } | undefined)?.name === "#root") return result;
      if ((items[0] as { name?: string } | undefined)?.name === "c") mostCells = Math.max(mostCells, this.length);
      if ((items[0] as { name?: string } | undefined)?.name === "row") mostRows = Math.max(mostRows, this.length);
      return result;
    };
    const cells = Array.from({ length: 128 }, (_, i) => `<c r="A${i + 1}"><v>2</v></c>`);
    const body = kind === "cells" ? '<row>' + cells.join('') + '</row>' : cells.map((c) => '<row>' + c + '</row>').join('');
    root = xml.parseWorksheet(worksheet('<sheetData>' + body + '</sheetData>'), () => { seen++; });
  } finally {
    Array.prototype.push = push;
  }
  expect(seen).toBe(128);
  expect(xml.el(root, "sheetData")!.children).toHaveLength(0);
  expect(kind === "cells" ? mostCells : mostRows).toBeLessThanOrEqual(1);
});

it("does not build the whole large worksheet tree", () => {
  const source = worksheet('<sheetData><row><c r="A1"><v>2</v></c></row></sheetData>', true);
  const spy = vi.spyOn(xml, "parseXml");
  expect(WorksheetParser.parse(source, "Data", []).cells.get("A1")!.value).toBe(2);
  expect(spy.mock.calls.filter(([text]) => text === source)).toHaveLength(0);
});

it.each([
  '<sheetData><row r="1" ht="24" customHeight="1"><c r="A1"><v>2</v></c><c r="A1"><v>8</v></c><c r="B1"><f>A1+1</f><v>9</v></c></row></sheetData>',
  '<sheetData><row><c r="A1" t="inlineStr"><is><r><t>Rich </t></r><r><t>text</t></r></is></c><c r="B1" t="s"><v>0</v></c></row></sheetData>',
  '<sheetData/><sheetData><row><c r="A1"><v>99</v></c></row></sheetData>',
  '<sheetData><row/><row><c r="A1"><v>2</v></c></row><row/></sheetData>',
  '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView><pane xSplit="1" ySplit="2"/></sheetView></sheetViews><cols><col min="1" max="2" width="12" customWidth="1"/></cols><sheetData><row><c r="A1"><v>2</v></c></row></sheetData><mergeCells><mergeCell ref="A2:B2"/></mergeCells><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/><headerFooter><oddFooter>&amp;R&amp;P</oddFooter></headerFooter>',
  '<sheetData><row><c r="A1"><v>2</v></c></row></sheetData><extLst><ext><x:dataValidations xmlns:x="urn:fixture"><x:dataValidation type="whole" sqref="B2" allowBlank="1" showErrorMessage="1"><x:formula1>1</x:formula1><x:formula2>5</x:formula2></x:dataValidation></x:dataValidations></ext></extLst>',
  '<sheetData><row><c r="A1" t="inlineStr"><is><t>' + 'x'.repeat(100000) + '</t></is></c></row></sheetData>',
  '<sheetData><row><c r="A1"><v>2',
])("keeps the same cell, metadata and malformed-input results (%#)", (body) => {
  expect(read(body, true)).toEqual(read(body));
});

it("keeps repeated output cells independently writable", () => {
  const result = read('<sheetData><row><c r="A1"><v>2</v></c><c r="A2"><v>2</v></c></row></sheetData>', true);
  const cells = (result.sheets as Array<{ cells: Record<string, { value: number }> }>)[0]!.cells;
  expect(cells.A1).not.toBe(cells.A2);
  cells.A1!.value = 9;
  expect(cells.A2!.value).toBe(2);
});

it("does not search all root metadata again for each streamed cell", () => {
  const find = Array.prototype.find;
  let searches = 0;
  vi.spyOn(Array.prototype, "find").mockImplementation(function (this: unknown[], predicate, thisArg) {
    if ((this[0] as { name?: string } | undefined)?.name === "ignored") searches++;
    return find.call(this, predicate, thisArg);
  });
  const body = '<ignored/>'.repeat(500) + '<sheetData><row>'
    + Array.from({ length: 500 }, (_, i) => `<c r="A${i + 1}"><v>2</v></c>`).join('') + '</row></sheetData>';
  expect(WorksheetParser.parse(worksheet(body, true), "Data", []).cells.size).toBe(500);
  expect(searches).toBeLessThan(20);
});

it("refuses read limits before large cells are built, with the same text", () => {
  const messages = [false, true].map((large) => {
    try {
      WorksheetParser.parse(worksheet('<sheetData><row r="3"><c r="A3"><v>2</v></c></row></sheetData>', large),
        "Data", [], {}, [], ReadLimits.from({ maxRows: 2 }));
    } catch (error) { return (error as Error).message; }
    throw new Error("The row limit was not enforced");
  });
  expect(messages[1]).toBe(messages[0]);
});

it("does not charge repeated strings from a declaration-refused large sheet", () => {
  const body = '<sheetData><row><c r="A1" t="s"><v>0</v></c></row></sheetData><!ELEMENT forbidden>';
  const sheet = WorksheetParser.parse(worksheet(body, true), "Data", [], {}, ["Shared"], ReadLimits.from({ maxRepeatedTextBytes: 1 }));
  expect(sheet.cells.size).toBe(0);
});
