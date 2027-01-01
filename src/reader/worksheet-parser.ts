import { Cell } from "../workbook/cell";
import type { CellComment } from "../workbook/cell-comment";
import type { CellFormat } from "../workbook/cell-format";
import type { CellPrimitive } from "../schema/types";
import { MergedRegion } from "../workbook/merged-region";
import { Sheet, type PrintSetup } from "../workbook/sheet";
import { parseDataValidations, type DefinedNames } from "./data-validations-parser";
import { textBytes, ReadLimits } from "./read-limits";
import { renderSi } from "./shared-strings-parser";
import { at, el, els, parseXml, parseWorksheet, type XmlNode } from "./xml";

/** Parses one xl/worksheets/sheetN.xml → Sheet. Mirrors PHP `WorksheetParser`. */
export const WorksheetParser = {
  parse(
    worksheetXml: string,
    name: string,
    stylesIndex: (CellFormat | null)[],
    comments: Record<string, CellComment> = {},
    sharedStrings: string[] = [],
    limits: ReadLimits | null = null,
    /** Every sheet being read, and what each name means here: what a list may point at. */
    sheetNames: string[] | ReadonlySet<string> = [name],
    definedNames: DefinedNames = new Map(),
    date1904 = false,
    /** Whether another sheet was read from this same part, so that these cells are copies. */
    again = false,
  ): Sheet {
    // Counted while streaming, BEFORE the parse builds the tree: a limit checked
    // on the parsed part would come after the memory was spent.
    limits?.worksheetPart(worksheetXml, again);
    const large = worksheetXml.length > 16 * 1024 * 1024;
    const streamedCells = new Map<string, Cell>();
    const sizes: number[] = [];
    const xml = large ? parseWorksheet(worksheetXml, (node) => {
      const cell = parseCell(node, stylesIndex, comments, sharedStrings, limits, sizes);
      if (cell) streamedCells.set(cell.address, cell);
    }) : parseXml(worksheetXml);
    if (!xml) return new Sheet(name);

    const cells = large ? streamedCells : parseCells(xml, stylesIndex, comments, sharedStrings, limits);
    const merges = parseMerges(xml);
    const metadataLimits = limits ?? ReadLimits.from();
    const columnWidths = parseColumnWidths(xml, metadataLimits);
    const [frozenRows, frozenCols] = parseFrozen(xml);

    const sheet = new Sheet(name, cells, merges, columnWidths, frozenRows, frozenCols, parseRowHeights(xml, metadataLimits, again), parsePrint(xml), [],
      parseDataValidations(xml, name, sheetNames, definedNames, date1904, limits));
    const [maxRow, maxCol] = sheet.extent();
    const hiddenRows = new Set<number>();
    for (const row of els(el(xml, "sheetData"), "row")) {
      const r = parseInt(at(row, "r") ?? "0", 10);
      if (r > 0 && r <= maxRow && ["1", "true"].includes(at(row, "hidden") ?? "")) {
        if (again && !hiddenRows.has(r)) metadataLimits.repeatedCells(1);
        hiddenRows.add(r);
      }
    }
    const ranges: [number, number][] = [];
    for (const col of els(el(xml, "cols"), "col")) {
      if (!["1", "true"].includes(at(col, "hidden") ?? "")) continue;
      const first = Math.max(1, parseInt(at(col, "min") ?? "0", 10));
      const last = Math.min(maxCol + 1, parseInt(at(col, "max") ?? "0", 10));
      if (first <= last) ranges.push([first, last]);
    }
    ranges.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    metadataLimits.expandedIndexes(ranges);
    const hiddenColumns: number[] = [];
    let next = 1;
    for (const [first, last] of ranges) {
      for (let i = Math.max(first, next); i <= last; i++) hiddenColumns.push(i - 1);
      next = Math.max(next, last + 1);
    }
    return sheet.with({ hiddenRows: [...hiddenRows].sort((a, b) => a - b), hiddenColumns });
  },
};

/** Rows with a CUSTOM height, in pixels (points / 0.75). Mirrors PHP WorksheetParser::parseRowHeights. */
function parseRowHeights(xml: XmlNode, limits: ReadLimits, again: boolean): Map<number, number> {
  const out = new Map<number, number>();
  const sheetData = el(xml, "sheetData");
  if (!sheetData) return out;
  for (const row of els(sheetData, "row")) {
    const r = parseInt(at(row, "r") ?? "0", 10);
    const custom = at(row, "customHeight");
    const ht = at(row, "ht");
    if (r > 0 && ht !== undefined && (custom === "1" || custom === "true")) {
      if (again && !out.has(r)) limits.repeatedCells(1);
      out.set(r, Math.round((parseFloat(ht) / 0.75) * 100) / 100);
    }
  }
  return out;
}

/** Print setup. Mirrors PHP WorksheetParser::parsePrint. */
function parsePrint(xml: XmlNode): PrintSetup | null {
  const fitToPage = ["1", "true"].includes(at(el(el(xml, "sheetPr"), "pageSetUpPr"), "fitToPage") ?? "");
  const setup = el(xml, "pageSetup");
  const o = at(setup, "orientation");
  const orientation = o === "portrait" || o === "landscape" ? o : null;
  const fitToWidth =
    fitToPage && setup !== undefined && at(setup, "fitToWidth") === "1" && ["0", ""].includes(at(setup, "fitToHeight") ?? "");
  const fitToPageOnly =
    fitToPage && setup !== undefined && at(setup, "fitToWidth") === "1" && at(setup, "fitToHeight") === "1";
  const oddFooter = el(el(xml, "headerFooter"), "oddFooter");
  const footer = oddFooter !== undefined ? parseFooterCodes(oddFooter.text) : null;
  if (orientation === null && !fitToWidth && !fitToPageOnly && footer === null) return null;
  return { orientation, fitToWidth, fitToPage: fitToPageOnly, footer };
}

/**
 * Excel header/footer codes back to three slots. Mirrors PHP
 * WorksheetParser::parseFooterCodes, code for code.
 */
export function parseFooterCodes(codes: string): PrintSetup["footer"] {
  const slots: Record<"left" | "center" | "right", string> = { left: "", center: "", right: "" };
  let current: "left" | "center" | "right" = "center";
  const len = codes.length;
  for (let i = 0; i < len; i++) {
    const ch = codes[i]!;
    if (ch !== "&" || i + 1 >= len) {
      slots[current] += ch;
      continue;
    }
    const next = codes[++i]!;
    if (next === "&") slots[current] += "&";
    else if (next === "L") current = "left";
    else if (next === "C") current = "center";
    else if (next === "R") current = "right";
    else if (next === "P") slots[current] += "{page}";
    else if (next === "N") slots[current] += "{pages}";
    else if (next === '"') {
      const close = codes.indexOf('"', i + 1);
      i = close === -1 ? len : close;
    } else if (/[0-9]/.test(next)) {
      while (i + 1 < len && /[0-9]/.test(codes[i + 1]!)) i++;
    } else if (next === "K") {
      i = Math.min(len - 1, i + 6);
    }
  }
  return slots.left === "" && slots.center === "" && slots.right === "" ? null : slots;
}

function parseCells(
  xml: XmlNode,
  stylesIndex: (CellFormat | null)[],
  comments: Record<string, CellComment>,
  sharedStrings: string[],
  limits: ReadLimits | null,
): Map<string, Cell> {
  const cells = new Map<string, Cell>();
  const sizes: number[] = [];
  const sheetData = el(xml, "sheetData");
  if (!sheetData) return cells;

  for (const row of els(sheetData, "row")) {
    for (const c of els(row, "c")) {
      const cell = parseCell(c, stylesIndex, comments, sharedStrings, limits, sizes);
      if (cell) cells.set(cell.address, cell);
    }
  }
  return cells;
}

/** One conversion shared by the small tree and the streaming reader. */
function parseCell(
  c: XmlNode,
  stylesIndex: (CellFormat | null)[],
  comments: Record<string, CellComment>,
  sharedStrings: string[],
  limits: ReadLimits | null,
  sizes: number[],
): Cell | null {
  const address = c.attrs["r"] ?? "";
  if (address === "") return null;

  const type = c.attrs["t"] ?? "n";
  const styleIdx = c.attrs["s"] !== undefined ? parseInt(c.attrs["s"], 10) : 0;
  const format = stylesIndex[styleIdx] ?? null;

  let formula: string | null = null;
  let cachedValue: CellPrimitive = null;
  let value: CellPrimitive = null;

  const f = el(c, "f");
  const v = el(c, "v");
  if (f) {
    formula = f.text;
    cachedValue = v ? coerceValue(v.text, type) : null;
  } else if (type === "inlineStr" && el(c, "is") && (el(el(c, "is"), "t") || el(el(c, "is"), "r"))) {
    // A rich inline string holds runs, not one <t>; it read as null until
    // the runs were joined as a shared string's are (PHP 2.11.5).
    value = renderSi(el(c, "is")!);
  } else if (type === "s" && v) {
    const idx = parseInt(v.text, 10);
    value = sharedStrings[idx] ?? "";
    // Text the file has once and every one of these cells has again.
    if (value !== "") limits?.repeatedText((sizes[idx] ??= textBytes(value)));
  } else if (v) {
    value = coerceValue(v.text, type);
  }

  const comment = comments[address] ?? null;
  return new Cell(address, value, formula, format, comment, cachedValue);
}

function coerceValue(raw: string, type: string): CellPrimitive {
  if (type === "b") return raw === "1" || raw === "true" || raw === "TRUE";
  if (type === "str") return raw;
  if (type === "inlineStr") return raw;
  if (raw === "") return null;
  if (/^-?\d+$/.test(raw)) return parseInt(raw, 10);
  if (/^\s*[+-]?(\d+(\.\d+)?|\.\d+)([eE][+-]?\d+)?$/.test(raw)) return parseFloat(raw);
  return raw;
}

function parseMerges(xml: XmlNode): MergedRegion[] {
  const out: MergedRegion[] = [];
  for (const m of els(el(xml, "mergeCells"), "mergeCell")) {
    const ref = m.attrs["ref"] ?? "";
    if (ref.includes(":")) {
      const [start, end] = ref.split(":", 2) as [string, string];
      out.push(new MergedRegion(start, end));
    }
  }
  return out;
}

function parseColumnWidths(xml: XmlNode, limits: ReadLimits): Map<number, number> {
  const given: Array<[min: number, max: number, width: number]> = [];
  for (const col of els(el(xml, "cols"), "col")) {
    if (col.attrs["customWidth"] === undefined) continue;
    const min = Math.max(0, parseInt(col.attrs["min"] ?? "0", 10));
    const max = parseInt(col.attrs["max"] ?? "0", 10);
    const excelWidth = Number(col.attrs["width"] ?? "0");
    if (min <= max) given.push([min, max, Math.round(excelWidth * 7 + 5)]);
  }

  limits.expandedIndexes(given);

  // Definitions may cover the same columns, and the last one counts. Each column
  // is still written once: a first pass puts the columns in the order they are
  // first named in, a second, from the end, gives each its width.
  const out = new Map<number, number>();
  eachOnce(given, (column) => out.set(column - 1, 0));
  eachOnce(given.reverse(), (column, width) => out.set(column - 1, width));
  return out;
}

/** Each number the ranges cover, once, with the value of the first range that covers it. */
function eachOnce(ranges: Array<[min: number, max: number, value: number]>, visit: (n: number, value: number) => void): void {
  // For a number already visited, one at or before the next that is not.
  const after = new Map<number, number>();
  for (const [min, max, value] of ranges) {
    for (let n = unvisited(after, min); n <= max; n = unvisited(after, n)) {
      visit(n, value);
      after.set(n, n + 1);
    }
  }
}

function unvisited(after: Map<number, number>, from: number): number {
  let n = from;
  for (let next = after.get(n); next !== undefined; next = after.get(n)) n = next;
  // What was stepped over now points straight here.
  for (let at = from; at !== n; ) {
    const next = after.get(at)!;
    after.set(at, n);
    at = next;
  }
  return n;
}

function parseFrozen(xml: XmlNode): [number, number] {
  for (const view of els(el(xml, "sheetViews"), "sheetView")) {
    const pane = el(view, "pane");
    if (!pane) continue;
    const rows = at(pane, "ySplit") !== undefined ? parseInt(at(pane, "ySplit")!, 10) : 0;
    const cols = at(pane, "xSplit") !== undefined ? parseInt(at(pane, "xSplit")!, 10) : 0;
    return [rows, cols];
  }
  return [0, 0];
}
