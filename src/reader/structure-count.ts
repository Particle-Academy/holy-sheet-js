import { ReadLimitExceeded } from "../exceptions";

/** The elements of a place that are each met once and hold nothing. */
const leaves = (...names: string[]): Record<string, string> => Object.fromEntries(names.map((name) => [name, "leaf"]));

const STRING = { t: "leaf", r: "run", rPh: "phonetic", phoneticPr: "leaf" };
const FONT = leaves(
  "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "rFont",
  "family", "charset", "scheme",
);
const FILL = { patternFill: "pattern", gradientFill: "leaf" };
const BORDER = {
  left: "side", right: "side", top: "side", bottom: "side", diagonal: "side",
  start: "side", end: "side", vertical: "side", horizontal: "side",
};
const ROWS = { "table-row": "odsRow", "table-rows": "rows", "table-header-rows": "rows", "table-row-group": "rows" };

/** Place => local name => place. `*` is any other name. The tables of PHP `StructureCount`. */
const PLACES: ReadonlyMap<string, ReadonlyMap<string, string>> = new Map(
  Object.entries<Record<string, string>>({
    // A worksheet part.
    sheet: { sheetData: "sheetData" },
    sheetData: { row: "row" },
    row: { c: "cell" },
    cell: { v: "leaf", f: "leaf", is: "string" },
    // The shared strings, and a string inside a cell.
    strings: { si: "item" },
    item: STRING,
    string: STRING,
    run: { rPr: "font", t: "leaf" },
    phonetic: { t: "leaf" },
    // xl/styles.xml, whose lists `maxStyles` counts.
    styles: {
      cellXfs: "xfs", cellStyleXfs: "xfs", cellStyles: "plain", numFmts: "plain",
      fonts: "fonts", fills: "fills", borders: "borders", dxfs: "dxfs",
    },
    xfs: { "*": "xf" },
    plain: { "*": "bare" },
    fonts: { "*": "fontEntry" },
    fills: { "*": "fillEntry" },
    borders: { "*": "borderEntry" },
    dxfs: { "*": "dxf" },
    xf: leaves("alignment", "protection"),
    fontEntry: FONT,
    font: FONT,
    fillEntry: FILL,
    fill: FILL,
    pattern: leaves("fgColor", "bgColor"),
    borderEntry: BORDER,
    border: BORDER,
    side: leaves("color"),
    dxf: { font: "font", fill: "fill", border: "border", ...leaves("numFmt", "alignment", "protection") },
    // content.xml and styles.xml of an .ods.
    ods: { styles: "odsStyles", "automatic-styles": "odsStyles", body: "body" },
    odsStyles: { "*": "odsStyle" },
    odsStyle: leaves(
      "table-cell-properties", "text-properties", "paragraph-properties", "table-properties", "table-column-properties",
      "table-row-properties", "number", "scientific-number", "fraction", "currency-symbol", "text", "text-content",
      "boolean", "era", "year", "month", "day", "day-of-week", "hours", "minutes", "seconds", "am-pm",
    ),
    body: { spreadsheet: "spreadsheet" },
    spreadsheet: { table: "table" },
    table: ROWS,
    rows: ROWS,
    odsRow: { "table-cell": "odsCell", "covered-table-cell": "odsCell" },
    odsCell: { p: "text", h: "text" },
    text: { span: "text", a: "text", s: "text", tab: "text", "line-break": "text" },
  }).map(([place, names]) => [place, new Map(Object.entries(names))]),
);

/** Places there may be any number of in one parent. */
const MANY: ReadonlySet<string> = new Set([
  "row", "cell", "item", "run", "phonetic", "xfs", "plain", "fonts", "fills", "borders", "dxfs", "xf", "bare",
  "fontEntry", "fillEntry", "borderEntry", "dxf", "odsStyles", "odsStyle", "table", "rows", "odsRow", "odsCell", "text",
]);

/** Places that count although what is in them is known. */
const FRAME: ReadonlySet<string> = new Set([
  "sheetData", "xfs", "plain", "fonts", "fills", "borders", "dxfs", "odsStyles", "body", "spreadsheet", "table", "rows",
]);

/**
 * Counts the XML elements of a part that are neither cells, nor strings, nor
 * styles, while the part streams (`maxStructureElements`). What belongs to one of
 * those is known by its place, and everything else counts: an element nobody knows,
 * a second `<v>` in one cell, a row without a cell, and whatever is inside any of
 * them. Mirrors PHP `Reader\StructureCount`, where the rest is documented.
 */
export class StructureCount {
  /** The place of the element at each depth, null where it is not known. */
  private readonly at: Array<string | null> = [];
  /** The names met once already in the element at each depth. */
  private readonly met: string[][] = [];
  /** The depth of a row no cell was met in yet, or -1. */
  private emptyRow = -1;

  /** `root`: the place of the part's root. `count`: the elements of the parts before it. */
  constructor(
    private readonly root: "sheet" | "strings" | "styles" | "ods",
    private count: number,
    private readonly max: number,
  ) {}

  /** One element, in document order, its root at depth 0. */
  element(depth: number, name: string): void {
    if (depth <= this.emptyRow) {
      this.emptyRow = -1;
      this.add();
    }
    let place: string | null = this.root;
    if (depth > 0) {
      const parent = this.at[depth - 1]!;
      const places = parent === null ? undefined : PLACES.get(parent);
      place = places?.get(name) ?? places?.get("*") ?? null;
      if (place !== null && !MANY.has(place)) {
        const met = this.met[depth - 1]!;
        if (met.includes(name)) place = null;
        else met.push(name);
      }
    }
    this.at[depth] = place;
    if (place === null) return this.add();
    if (place === "leaf") return;
    const met = this.met[depth];
    if (met === undefined) this.met[depth] = [];
    else met.length = 0;
    if (place === "cell" || place === "odsCell") this.emptyRow = -1;
    else if (place === "row" || place === "odsRow") this.emptyRow = depth;
    else if (depth === 0 || FRAME.has(place)) this.add();
  }

  /** The count with this part's, once it has all been met. */
  total(): number {
    if (this.emptyRow >= 0) {
      this.emptyRow = -1;
      this.add();
    }
    return this.count;
  }

  private add(): void {
    if (++this.count > this.max) throw new ReadLimitExceeded("maxStructureElements", this.max, this.count);
  }
}
