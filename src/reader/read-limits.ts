import { ArchiveRefused, ReadLimitExceeded, type ReadLimitName } from "../exceptions";
import { phpTrim, utf8Length } from "../util";
import { CellAddress } from "../workbook/cell-address";
import { DEFAULT_ARCHIVE_LIMITS, resolveArchiveLimits, type ArchiveLimits } from "../zip/source-archive";
import { checkTags } from "../zip/tag-limit";
import { OdsBudget } from "../zip/ods-budget";
import { StructureCount } from "./structure-count";
import { countXml, scanXml } from "./xml";

/** Positive integers keyed by limit name; any subset overrides the defaults. */
export interface ReadLimitOptions {
  maxRows?: number;
  maxColumns?: number;
  /** Workbook data cells plus materialized XLSX widths and hidden-column indexes. */
  maxCells?: number;
  maxSharedStrings?: number;
  maxDataValidations?: number;
  /** Additional cell/ODS hidden-index copies and reused XLSX row metadata; stored first uses are free. */
  maxRepeatedCells?: number;
  /** Bytes of text cells share or repeat, for every cell that has it: shared strings, repeated cells, runs of spaces. */
  maxRepeatedTextBytes?: number;
  maxMergedRegions?: number;
  /** `<col>` elements of one sheet. */
  maxColumnDefinitions?: number;
  maxSheets?: number;
  /** Entries of the workbook's style lists: cell formats, fonts, fills, borders and the like, or the styles of an `.ods`. */
  maxStyles?: number;
  /**
   * XML elements of the workbook that are not cells, strings or styles: defined names, relationships, comments,
   * hyperlinks, validations, conditional formats, drawings, charts, rows without a cell, elements nobody knows.
   */
  maxStructureElements?: number;
  /** XML elements of one part, whether the read uses them or not. */
  maxElements?: number;
  /** XML elements in all unique parsed ODS parts, before any tree. Independent of XLSX. */
  maxOdsElements?: number;
  /** Attributes in all unique parsed ODS parts, namespace declarations included. */
  maxOdsAttributes?: number;
  /** Attributes of one XML element. */
  maxAttributes?: number;
  /** Namespace declarations in scope, added up over the XML elements and attributes of the file. */
  maxNamespaceLookups?: number;
}

/** What `read()` / `describe()` take as `limits`: the read limits and the archive limits. */
export type AllReadLimits = ReadLimitOptions & ArchiveLimits;

/**
 * The defaults, at the default archive limits. Mirrors PHP
 * `ReadLimits::DEFAULTS`, where the reason for each is. Five of them grow with
 * an archive limit the app raised, so raising the byte limits for a large
 * workbook is still enough to read it: see `ReadLimits.from`.
 */
export const DEFAULT_READ_LIMITS: Readonly<Required<ReadLimitOptions>> = Object.freeze({
  maxRows: 1048576,
  maxColumns: 16384,
  maxCells: 5368709,
  maxSharedStrings: 20000000,
  maxDataValidations: 100000,
  maxRepeatedCells: 250000,
  maxRepeatedTextBytes: 268435456,
  maxMergedRegions: 100000,
  maxColumnDefinitions: 16384,
  maxSheets: 10000,
  maxStyles: 50000,
  maxStructureElements: 500000,
  maxElements: 8388608,
  maxOdsElements: 2500000,
  maxOdsAttributes: 4000000,
  maxAttributes: 256,
  maxNamespaceLookups: 268435456,
});

/** The most `maxCells` grows to by itself. An app can still set more. */
export const MOST_CELLS = 20000000;

/** V8 holds this many entries in one Map, and a sheet's cells are one. No limit raises it. */
const MAX_SHEET_CELLS = 16777216;

/** The lists whose entries are styles, directly under the root of a part: `.xlsx`, then `.ods`. */
const STYLE_LISTS: ReadonlySet<string> = new Set([
  "cellXfs", "cellStyleXfs", "cellStyles", "fonts", "fills", "borders", "numFmts", "dxfs",
  "styles", "automatic-styles",
]);

/** What a part used again counts for at least, so that tiny ones are bounded too. */
const LEAST_REUSED_BYTES = 4096;

/**
 * How big a spreadsheet a read will expand, beyond the archive guard's byte
 * limits. Mirrors PHP `Reader\ReadLimits`: per-sheet rows and columns, a
 * workbook-wide cell count, the shared-strings table; each checked before the
 * thing it counts is built. Configured like the archive limits: an unknown key
 * or anything but a positive integer is `ArchiveRefused("read_limits")`.
 *
 * @internal one instance per read; it carries the running cell count
 */
export class ReadLimits {
  private ods: OdsBudget | null = null;

  forOds(): this { this.ods ??= new OdsBudget(this.limits); return this; }
  odsPart(name: string, xml: Uint8Array): void { this.ods?.check(xml, name); }

  private cells = 0;
  private validations = 0;
  private repeatedCellCount = 0;
  private textBytes = 0;
  private merges = 0;
  /** The styles of each part counted so far, by name. */
  private readonly styles = new Map<string, number>();
  private structureCount = 0;
  /** The elements of each part that holds only structure, by name. */
  private readonly structureOf = new Map<string, number>();
  private reusedBytes = 0;
  private namespaceLookups = 0;
  /** The namespace lookups of each part read so far, by name. */
  private readonly partsRead = new Map<string, number>();
  private readonly letterCache = new Map<string, number>();

  private constructor(
    private readonly limits: Required<ReadLimitOptions>,
    /** The archive limits, resolved over their defaults. */
    readonly archive: Required<ArchiveLimits>,
  ) {}

  /**
   * Any limit, by name (since 2.14.0 the archive limits too).
   * A read limit that is not a positive integer, or a name that is no limit,
   * is `ArchiveRefused("read_limits")`; a bad archive limit is
   * `ArchiveRefused("archive_limits")`. The message names the setting. Every
   * key is checked before anything is opened. Mirrors PHP `ReadLimits::from`.
   *
   * A limit that is not given has its default, and five defaults are at least a
   * share of an archive limit: `maxCells` one for 50 bytes of `maxExpandedBytes`
   * (to 20,000,000), `maxRepeatedTextBytes` all of it, `maxElements` one for 8
   * bytes of `maxPartBytes`, `maxNamespaceLookups` 4 for each byte of
   * `maxPartBytes` or 1 for each of `maxExpandedBytes`, whichever is more. No ordinary file is that dense, so these stop a
   * crafted one without asking an app that raised the byte limits for more.
   * `maxColumnDefinitions` is at least `maxColumns`.
   */
  static from(options: unknown = {}): ReadLimits {
    if (options === null || typeof options !== "object" || Array.isArray(options)) throw new ArchiveRefused("read_limits");
    const read: Record<string, unknown> = {};
    const archive: Record<string, unknown> = {};
    for (const [key, value] of Object.entries(options)) {
      if (Object.prototype.hasOwnProperty.call(DEFAULT_ARCHIVE_LIMITS, key)) {
        archive[key] = value;
        continue;
      }
      const known = Object.prototype.hasOwnProperty.call(DEFAULT_READ_LIMITS, key);
      if (!known || !Number.isSafeInteger(value) || (value as number) < 1) throw ArchiveRefused.badSetting("read_limits", key, known);
      read[key] = value;
    }
    const bytes = resolveArchiveLimits(archive);
    const limits = { ...DEFAULT_READ_LIMITS, ...(read as ReadLimitOptions) };
    const atLeast = (key: ReadLimitName, value: number): void => {
      if (read[key] === undefined) limits[key] = Math.max(limits[key], value);
    };
    atLeast("maxCells", Math.min(MOST_CELLS, Math.floor(bytes.maxExpandedBytes / 50)));
    atLeast("maxRepeatedTextBytes", bytes.maxExpandedBytes);
    atLeast("maxElements", Math.floor(bytes.maxPartBytes / 8));
    atLeast("maxColumnDefinitions", limits.maxColumns);
    atLeast("maxNamespaceLookups", Math.max(4 * bytes.maxPartBytes, bytes.maxExpandedBytes));
    return new ReadLimits(limits, bytes);
  }

  max(limit: ReadLimitName): number {
    return this.limits[limit];
  }

  sharedStrings(count: number): void {
    check("maxSharedStrings", this.limits.maxSharedStrings, count);
  }

  /** The ranges one more data validation covers, before a rule is built for each. */
  dataValidations(ranges: number): void {
    this.validations += ranges;
    check("maxDataValidations", this.limits.maxDataValidations, this.validations);
  }

  /** The sheets a read is about to build. */
  sheets(count: number): void {
    check("maxSheets", this.limits.maxSheets, count);
  }

  /**
   * Count the styles of a part BEFORE it is parsed, and add them to those of the
   * workbook's other parts, and with them its elements that are neither styles
   * nor, in an `.ods`, cells. A part is counted once, however many times it is
   * parsed. Every entry of every list counts, whether the read uses it or not.
   * Mirrors PHP `ReadLimits::stylesPart`.
   */
  stylesPart(name: string, src: string, root: "styles" | "ods" = "ods"): void {
    if (this.styles.has(name)) return;
    let count = 0;
    let inList = false;
    this.counting(root, (every) => scanXml(src, 2, (depth, element) => {
      if (depth === 1) inList = STYLE_LISTS.has(element);
      else if (depth === 2 && inList) count++;
    }, every));
    this.styles.set(name, count);
    let all = 0;
    for (const styles of this.styles.values()) all += styles;
    check("maxStyles", this.limits.maxStyles, all);
  }

  /** Merged regions about to be built. */
  mergedRegions(count: number): void {
    this.merges += count;
    check("maxMergedRegions", this.limits.maxMergedRegions, this.merges);
  }

  /** Additional copies; data-cell copies also pass through sheet(), row-metadata copies do not. */
  repeatedCells(count: number): void {
    this.repeatedCellCount += count;
    check("maxRepeatedCells", this.limits.maxRepeatedCells, this.repeatedCellCount);
  }

  /** Count materialized column records against maxCells, once per index in a list. */
  expandedIndexes(ranges: ReadonlyArray<readonly number[]>): void {
    let next = -Infinity;
    for (const range of [...ranges].sort((a, b) => a[0]! - b[0]! || a[1]! - b[1]!)) {
      const first = Math.max(range[0]!, next), last = range[1]!;
      if (first > last) continue;
      const left = this.limits.maxCells - this.cells;
      this.cells += Math.min(last - first, left) + 1;
      check("maxCells", this.limits.maxCells, this.cells);
      next = last + 1;
    }
  }

  /** ODS ranges are disjoint; the stored occurrence is free, additional copies are not. */
  repeatedIndexes(ranges: ReadonlyArray<readonly number[]>): void {
    for (const [first, last] of ranges) {
      if (last! <= first!) continue;
      const copies = last! - first!;
      const left = this.limits.maxRepeatedCells - this.repeatedCellCount;
      this.repeatedCells(Math.min(copies, left + 1));
    }
  }

  /** Bytes of text (UTF-8) one more use of a shared or repeated text comes to, before it is made. */
  repeatedText(bytes: number): void {
    this.textBytes += bytes;
    check("maxRepeatedTextBytes", this.limits.maxRepeatedTextBytes, this.textBytes);
  }

  /**
   * One part of the package, BEFORE it is parsed. Refuses more elements, or more
   * attributes on one element, than the limits allow: every element of a part
   * becomes a node, used or not. A part read a second time (many sheets may name
   * one part) costs its bytes again, and those count against `maxExpandedBytes`
   * as the first reading's did, and its namespace lookups count again. True when
   * it was read before. `src` is the text of `raw`.
   *
   * `mixed`: a worksheet, the shared strings, the styles or an `.ods` part, whose
   * elements are not all structure. `worksheetPart`, `sharedStringsPart` and
   * `stylesPart` count those that are, and the caller goes on to one of them.
   */
  part(name: string, src: string, raw: Uint8Array, mixed = false): boolean {
    const again = this.bytesOf(name, src, raw, mixed);
    if (!mixed) this.structure(this.structureOf.get(name)!);
    return again;
  }

  private bytesOf(name: string, src: string, raw: Uint8Array, mixed: boolean): boolean {
    const again = this.partsRead.get(name);
    if (again !== undefined) {
      this.reusedBytes += Math.max(raw.length, LEAST_REUSED_BYTES);
      if (this.reusedBytes > this.archive.maxExpandedBytes) {
        throw ArchiveRefused.overLimit("maxExpandedBytes", this.archive.maxExpandedBytes, this.reusedBytes);
      }
      this.namespaceLookups += again;
      check("maxNamespaceLookups", this.limits.maxNamespaceLookups, this.namespaceLookups);
      if (!mixed && !this.structureOf.has(name)) this.structureOf.set(name, this.countElements(src, true));
      return true;
    }
    const before = this.namespaceLookups;
    const elements = this.nodes(src, raw, !mixed);
    if (!mixed) this.structureOf.set(name, elements);
    this.partsRead.set(name, this.namespaceLookups - before);
    return false;
  }

  /** A part that says what the package is, before it is parsed: all of it is structure. */
  declaration(src: string, raw: Uint8Array): void {
    this.structure(this.nodes(src, raw, true));
  }

  /**
   * The elements of one part, the attributes of each and the namespace lookups of
   * the file with it, against the limits, before it is parsed. `src` is the text of `raw`.
   */
  elements(src: string, raw: Uint8Array): void {
    this.nodes(src, raw, false);
  }

  private nodes(src: string, raw: Uint8Array, structure: boolean): number {
    this.namespaceLookups = checkTags(raw, this.limits.maxAttributes, this.limits.maxNamespaceLookups, this.namespaceLookups);
    return this.countElements(src, structure);
  }

  /** The elements of a part, at most those the limits still allow. */
  private countElements(src: string, structure: boolean): number {
    const left = structure ? this.limits.maxStructureElements - this.structureCount : Infinity;
    const most = Math.min(this.limits.maxElements, left);
    let elements = 0;
    countXml(src, (count) => {
      elements = count;
      if (count <= most) return;
      check("maxElements", this.limits.maxElements, count);
      this.structure(left + 1);
    });
    return elements;
  }

  /** More elements that are neither cells, strings nor styles. */
  private structure(elements: number): void {
    const most = this.limits.maxStructureElements;
    this.structureCount += elements;
    // One past it, however many more there are: a part that streams is left there too.
    check("maxStructureElements", most, Math.min(this.structureCount, most + 1));
  }

  /** Counts the structure of a part while `scan` goes through it. */
  private counting(root: "sheet" | "strings" | "styles" | "ods", scan: (every: (depth: number, name: string) => void) => void): void {
    const structure = new StructureCount(root, this.structureCount, this.limits.maxStructureElements);
    scan((depth, name) => structure.element(depth, name));
    this.structureCount = structure.total();
  }

  /** The cells of one sheet, against what this runtime can hold at any limit. */
  oneSheet(cells: number): void {
    check("maxCells", MAX_SHEET_CELLS, cells);
  }

  /** One sheet's extent and cell count, checked in order: rows, columns, cells. */
  sheet(rows: number, columns: number, cells: number): void {
    check("maxRows", this.limits.maxRows, rows);
    check("maxColumns", this.limits.maxColumns, columns);
    this.cells += cells;
    check("maxCells", this.limits.maxCells, this.cells);
  }

  /**
   * Count a worksheet part BEFORE it is parsed: the highest row a `<row r>` or
   * a cell uses, the highest column a cell or a `<col max>` uses, and every
   * `<c>` element, and with them the elements that are no part of a cell. Streams the text (`scanXml`), building no nodes: until
   * 2.14.0 this walked the parsed tree, so a limit refused a 10,000,000-cell
   * sheet only after the whole tree was built. Matches what the parse reads:
   * the root's first `cols` and `sheetData`, their `col` / `row` children, and
   * a row's `c` children, by local name. The cell count refuses the moment
   * the workbook passes `maxCells` (the message says "at least"). Mirrors PHP
   * `ReadLimits::worksheetPart`.
   */
  worksheetPart(src: string, again = false): void {
    let rows = 0;
    let columns = 0;
    let cells = 0;
    let seenCols = false;
    let seenSheetData = false;
    let seenMerges = false;
    let definitions = 0;
    let merges = 0;
    let inside: "cols" | "sheetData" | "mergeCells" | null = null;
    let inRow = false;
    this.counting("sheet", (every) => scanXml(src, 3, (depth, name, attrs) => {
      if (depth === 1) {
        inside = null;
        if (name === "cols" && !seenCols) [inside, seenCols] = ["cols", true];
        else if (name === "sheetData" && !seenSheetData) [inside, seenSheetData] = ["sheetData", true];
        else if (name === "mergeCells" && !seenMerges) [inside, seenMerges] = ["mergeCells", true];
        return;
      }
      if (depth === 2) {
        inRow = false;
        if (inside === "cols" && name === "col") {
          definitions++;
          columns = Math.max(columns, attrNumber(attrs["max"]));
        } else if (inside === "mergeCells" && name === "mergeCell") merges++;
        else if (inside === "sheetData" && name === "row") {
          rows = Math.max(rows, attrNumber(attrs["r"]));
          inRow = true;
        }
        return;
      }
      if (depth !== 3 || !inRow || name !== "c") return;
      if (++cells + this.cells > this.limits.maxCells) {
        throw new ReadLimitExceeded("maxCells", this.limits.maxCells, cells + this.cells);
      }
      [columns, rows] = this.cellExtent(attrs["r"] ?? "", columns, rows);
    }, every));
    this.sheet(rows, columns, cells);
    this.oneSheet(cells);
    if (again) this.repeatedCells(cells);
    check("maxColumnDefinitions", this.limits.maxColumnDefinitions, definitions);
    this.mergedRegions(merges);
  }

  /** Count a shared-strings part's `si` entries BEFORE it is parsed. Mirrors PHP `ReadLimits::sharedStringsPart`. */
  sharedStringsPart(src: string): void {
    let count = 0;
    this.counting("strings", (every) => scanXml(src, 1, (depth, name) => {
      if (depth === 1 && name === "si") count++;
    }, every));
    this.sharedStrings(count);
  }

  /** The extent one cell address adds: `[columns, rows]` after it. */
  private cellExtent(r: string, columns: number, rows: number): [number, number] {
    const m = /^([A-Z]{1,7})([0-9]{1,15})$/.exec(r);
    if (m) {
      // The canonical form every writer emits; address() gives the same answer.
      let col = this.letterCache.get(m[1]!);
      if (col === undefined) {
        col = CellAddress.index(m[1]!);
        if (this.letterCache.size < 20000) this.letterCache.set(m[1]!, col);
      }
      return [Math.max(columns, col + 1), Math.max(rows, Number(m[2]))];
    }
    const at = readAddress(r);
    return at === null ? [columns, rows] : [Math.max(columns, at[0] + 1), Math.max(rows, at[1])];
  }
}

/** The bytes of text in one cell, as `repeatedText` counts them. */
export function textBytes(...texts: unknown[]): number {
  let bytes = 0;
  for (const text of texts) if (typeof text === "string") bytes += utf8Length(text);
  return bytes;
}

function check(limit: ReadLimitName, max: number, actual: number): void {
  if (actual > max) throw new ReadLimitExceeded(limit, max, actual);
}

/**
 * `[column index, row]` of an A1 address, or null. Mirrors PHP
 * `ReadLimits::address`: trimmed with trim()'s set, upper-cased ASCII only, at
 * most seven letters and fifteen digits so the numbers stay exact.
 */
export function readAddress(address: string): [number, number] | null {
  const m = /^([A-Z]{1,7})([0-9]{1,15})$/.exec(phpTrim(address).replace(/[a-z]/g, (ch) => ch.toUpperCase()));
  return m ? [CellAddress.index(m[1]!), Number(m[2])] : null;
}

/** A row or column number from an attribute; mirrors PHP `ReadLimits::number`. */
function attrNumber(value: string | undefined): number {
  const v = phpTrim(value ?? "");
  if (!/^[0-9]+$/.test(v)) return 0;
  return v.replace(/^0+/, "").length > 15 ? 1e15 : Number(v);
}
