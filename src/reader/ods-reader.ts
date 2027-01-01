import { unzipSync } from "../zip";
import { filesView, sourceKind } from "../zip/office-template";
import { Cell } from "../workbook/cell";
import { CellAddress } from "../workbook/cell-address";
import { CellComment } from "../workbook/cell-comment";
import type { CellFormat } from "../workbook/cell-format";
import { MergedRegion } from "../workbook/merged-region";
import { Sheet } from "../workbook/sheet";
import { Workbook } from "../workbook/workbook";
import type { CellPrimitive } from "../schema/types";
import { NS, asciiLower, attr, child, ownText, phpInt, phpIsNumeric, phpTrim } from "./ods/ns";
import { odsFormulaToA1 } from "./ods/ods-formula";
import { OdsStyles } from "./ods/ods-styles";
import { paragraphs } from "./ods/ods-text";
import { SheetNotFoundException } from "../exceptions";
import { ReadLimits, textBytes } from "./read-limits";
import { WorkbookSchema, visibleActiveSheet } from "./workbook-schema";
import { decodePart, parseXml, type XmlNode } from "./xml";

/** Sheet bounds. A repeat past them is padding, and is not followed. */
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

/** Days from the spreadsheet epoch (1899-12-30) to the Unix epoch. */
const UNIX_EPOCH_SERIAL = 25569;


/** Disjoint column-style runs, without expanding repeated padding. */
type ColumnStyles = [first: number, last: number, style: string][];

/** One cell element with what is in it, and the columns it stands for. */
interface Run {
  column: number;
  count: number;
  read: ReadCell | null;
  span: [number, number];
  style: string;
}

interface ReadCell {
  value: CellPrimitive;
  formula: string | null;
  cached: CellPrimitive;
  type: string | null;
  currency: string | null;
  dateHasTime: boolean;
  comment: CellComment | null;
  /** A date or time value as Unix seconds (UTC), until the format decides date or datetime. */
  seconds: number | null;
}

interface SheetState {
  row: number;
  cells: Map<string, Cell>;
  merges: MergedRegion[];
  hiddenRows: [number, number][];
}

/**
 * OpenDocument Spreadsheet (.ods) reader — bytes → Holy Sheet schema, the same
 * schema the xlsx reader returns. Mirrors PHP `Reader\OdsReader`, where what is
 * and is not mapped is documented.
 */
export class OdsReader {
  describe(bytes: Uint8Array): Record<string, unknown> {
    return WorkbookSchema.fromWorkbook(this.readWorkbook(bytes));
  }

  readWorkbook(bytes: Uint8Array): Workbook {
    return this.readFiles(unzipSync(bytes));
  }

  /** The running read limits for this read; set by readFiles(). */
  private limits: ReadLimits | null = null;

  /**
   * Read an already-unzipped package (name -> bytes). `only` reads just the
   * table of that name; an unknown name throws SheetNotFoundException.
   */
  readFiles(files: Record<string, Uint8Array>, only: string | null = null, limits: ReadLimits | null = null): Workbook {
    const counted = (this.limits = (limits ?? ReadLimits.from()).forOds());
    const kind = sourceKind(filesView(files), counted);
    const getText = (name: string, mixed = false): string | null => {
      if (!files[name]) return null;
      const text = decodePart(files[name]);
      counted.part(name, text, files[name], mixed);
      counted.odsPart(name, files[name]);
      return text;
    };

    const content = getText("content.xml", true);
    if (content === null) throw new Error("[holy-sheet] missing content.xml");
    // Its automatic styles and its structure, counted before the parse builds them.
    counted.stylesPart("content.xml", content);
    const contentDoc = parseXml(content, { namespaces: true });
    if (!contentDoc) throw new Error("[holy-sheet] failed to parse content.xml");
    const stylesText = getText("styles.xml", true);
    if (stylesText !== null) counted.stylesPart("styles.xml", stylesText);
    const stylesDoc = stylesText === null ? null : parseXml(stylesText, { namespaces: true });

    const styles = new OdsStyles(contentDoc, stylesDoc);

    const sheets: Sheet[] = [];
    const spreadsheet = child(child(contentDoc, NS.OFFICE, "body"), NS.OFFICE, "spreadsheet");
    const tables = (spreadsheet?.children ?? []).filter((t) => t.ns === NS.TABLE && t.name === "table");
    if (only !== null) {
      const names = tables.map((t) => attr(t, NS.TABLE, "name") ?? "");
      if (!names.includes(only)) throw new SheetNotFoundException(only, names);
    }
    const wanted = only === null ? tables : tables.filter((t) => (attr(t, NS.TABLE, "name") ?? "") === only);
    counted.sheets(wanted.length);
    const hiddenStyles = hiddenTableStyles(contentDoc);
    for (const table of wanted) {
      let sheet = this.readSheet(table, styles);
      if (hiddenStyles.has(attr(table, NS.TABLE, "style-name") ?? "")) sheet = sheet.with({ state: "hidden" });
      sheets.push(sheet);
    }

    // A read narrowed to one table is not the workbook, so it names no active sheet.
    let active: number | null = null;
    if (only === null && sheets.length > 0) {
      const settings = getText("settings.xml");
      const name = settings === null ? null : activeTable(settings);
      const index = name === null ? -1 : sheets.findIndex((s) => s.name === name);
      active = index < 0 ? 0 : index;
    }

    const meta = getText("meta.xml");
    return new Workbook(sheets, meta === null ? {} : readMeta(meta), kind, false, visibleActiveSheet(sheets, active));
  }

  private readSheet(table: XmlNode, styles: OdsStyles): Sheet {
    const columns: ColumnStyles = [];
    const hiddenColumns: [number, number][] = [];
    collectColumns(table, columns, { next: 0 }, hiddenColumns);

    const state: SheetState = { row: 0, cells: new Map(), merges: [], hiddenRows: [] };
    this.walkRows(table, styles, columns, state);

    const sheet = new Sheet(attr(table, NS.TABLE, "name") ?? "", state.cells, state.merges);
    const [maxRow, maxCol] = sheet.extent();
    return sheet.with({ hiddenRows: expandRanges(state.hiddenRows, 1, maxRow, this.limits), hiddenColumns: expandRanges(hiddenColumns, 0, maxCol, this.limits) });
  }

  private walkRows(container: XmlNode, styles: OdsStyles, columns: ColumnStyles, state: SheetState): void {
    for (const el of container.children) {
      if (state.row >= MAX_ROWS) return;
      if (el.ns !== NS.TABLE) continue;

      if (el.name === "table-row") {
        this.readRow(el, styles, columns, state);
      } else if (el.name === "table-header-rows" || el.name === "table-rows" || el.name === "table-row-group") {
        this.walkRows(el, styles, columns, state);
      }
    }
  }

  private readRow(row: XmlNode, styles: OdsStyles, columns: ColumnStyles, state: SheetState): void {
    const repeat = Math.max(1, phpInt(attr(row, NS.TABLE, "number-rows-repeated") ?? "1"));
    const rowStyle = attr(row, NS.TABLE, "default-cell-style-name") ?? "";
    if (isHiddenVisibility(row)) state.hiddenRows.push([state.row + 1, state.row + repeat]);

    // One pass over the cells, reading each one that holds anything ONCE,
    // however many columns and rows it repeats across.
    const runs: Run[] = [];
    let column = 0;
    for (const cell of row.children) {
      if (cell.ns !== NS.TABLE || (cell.name !== "table-cell" && cell.name !== "covered-table-cell")) continue;

      const span: [number, number] =
        cell.name === "table-cell"
          ? [
              Math.max(1, phpInt(attr(cell, NS.TABLE, "number-columns-spanned") ?? "1")),
              Math.max(1, phpInt(attr(cell, NS.TABLE, "number-rows-spanned") ?? "1")),
            ]
          : [1, 1];
      const read = readCell(cell, this.limits);

      const count = Math.max(1, phpInt(attr(cell, NS.TABLE, "number-columns-repeated") ?? "1"));
      if (read !== null || span[0] !== 1 || span[1] !== 1) {
        const style = attr(cell, NS.TABLE, "style-name") ?? "";
        runs.push({ column, count: Math.min(count, MAX_COLUMNS - column), read, span, style });
      }

      column += count;
      if (column >= MAX_COLUMNS) break;
    }

    if (runs.length === 0) {
      state.row += repeat;
      return;
    }

    // The whole repeat block is counted before any of it is expanded: one cell
    // repeated across a sheet is billions of cells from one element, and so is
    // an empty one that spans its neighbours, as a merged region for each.
    const rowsHere = Math.min(repeat, MAX_ROWS - state.row);
    if (this.limits !== null) {
      let width = 0;
      let values = 0;
      let stored = 0;
      let spans = 0;
      let text = 0;
      for (const { column, count, read, span } of runs) {
        width = Math.max(width, column + count);
        if (span[0] !== 1 || span[1] !== 1) spans += count;
        if (read === null) continue;
        values += count;
        stored++;
        const copies = count * rowsHere - 1;
        if (copies > 0) text += copies * textBytes(read.value, read.formula, read.cached, read.comment?.text, read.comment?.author);
      }
      this.limits.sheet(state.row + rowsHere, width, values * rowsHere);
      this.limits.oneSheet(state.cells.size + values * rowsHere);
      this.limits.repeatedCells(values * rowsHere - stored);
      this.limits.mergedRegions(spans * rowsHere);
      this.limits.repeatedText(text);
    }

    // What is the same in every row the block repeats is worked out once.
    const entries: Array<{ letter: string; until: string | null; down: number; read: ReadCell | null; format: CellFormat | null; value: CellPrimitive }> = [];
    for (const { column, count, read, span, style } of runs) {
      for (let col = column; col < column + count; col++) {
        const merged = span[0] !== 1 || span[1] !== 1;
        const until = merged ? CellAddress.letter(Math.min(col + span[0], MAX_COLUMNS) - 1) : null;
        let format: CellFormat | null = null;
        let value: CellPrimitive = null;
        if (read !== null) {
          const styleName = style !== "" ? style : rowStyle !== "" ? rowStyle : (columnStyle(columns, col) ?? "Default");
          format = styles.cellFormat(styleName, read.type, read.currency, read.dateHasTime);
          value = read.value;
          if (read.seconds !== null) {
            // A date or time value always has a date or datetime format by now.
            value = isoFromSeconds(read.seconds, format?.displayFormat !== "date" || read.seconds % 86400 !== 0);
          }
        }
        entries.push({ letter: CellAddress.letter(col), until, down: span[1] - 1, read, format, value });
      }
    }

    for (let r = 0; r < rowsHere; r++) {
      const rowNumber = state.row + 1;
      for (const { letter, until, down, read, format, value } of entries) {
        const address = letter + rowNumber;
        if (until !== null) state.merges.push(new MergedRegion(address, until + Math.min(rowNumber + down, MAX_ROWS)));
        if (read === null) continue;
        state.cells.set(address, new Cell(address, value, read.formula, format, read.comment, read.cached));
      }
      state.row++;
    }
  }
}

/**
 * Store column default styles as disjoint runs, without expanding padding.
 */
function collectColumns(container: XmlNode, columns: ColumnStyles, cursor: { next: number }, hidden: [number, number][] = []): void {
  for (const el of container.children) {
    if (el.ns === NS.TABLE && el.name === "table-column") {
      const repeat = Math.max(1, phpInt(attr(el, NS.TABLE, "number-columns-repeated") ?? "1"));
      const style = attr(el, NS.TABLE, "default-cell-style-name") ?? "";
      if (style !== "") {
        columns.push([cursor.next, Math.min(cursor.next + repeat, MAX_COLUMNS) - 1, style]);
      }
      if (isHiddenVisibility(el)) hidden.push([cursor.next, cursor.next + repeat - 1]);
      cursor.next += repeat;
    } else if (
      el.ns === NS.TABLE &&
      (el.name === "table-columns" || el.name === "table-header-columns" || el.name === "table-column-group")
    ) {
      collectColumns(el, columns, cursor, hidden);
    }
    if (cursor.next >= MAX_COLUMNS) return;
  }
}

/** Expand only through the occupied extent, as PHP does for repeated ODS padding. */
function expandRanges(ranges: [number, number][], min: number, max: number, limits: ReadLimits | null): number[] {
  const clamped: [number, number][] = ranges.map(([first, last]) => [Math.max(first, min), Math.min(last, max)]);
  limits?.expandedIndexes(clamped);
  const out = new Set<number>();
  for (const [first, last] of clamped) for (let i = first; i <= last; i++) out.add(i);
  return [...out].sort((a, b) => a - b);
}

function columnStyle(columns: ColumnStyles, column: number): string | undefined {
  let low = 0, high = columns.length - 1;
  while (low <= high) {
    const mid = Math.floor((low + high) / 2);
    const [first, last, style] = columns[mid]!;
    if (column < first) high = mid - 1;
    else if (column > last) low = mid + 1;
    else return style;
  }
  return undefined;
}

function isHiddenVisibility(node: XmlNode): boolean {
  return ["collapse", "filter"].includes(attr(node, NS.TABLE, "visibility") ?? "");
}

function hiddenTableStyles(content: XmlNode): Set<string> {
  const out = new Set<string>();
  for (const style of child(content, NS.OFFICE, "automatic-styles")?.children ?? []) {
    if (style.ns !== NS.STYLE || style.name !== "style" || attr(style, NS.STYLE, "family") !== "table") continue;
    if (attr(child(style, NS.STYLE, "table-properties"), NS.TABLE, "display") === "false") out.add(attr(style, NS.STYLE, "name") ?? "");
  }
  return out;
}

/**
 * Everything about a cell that does not depend on where it is, or null when it
 * holds nothing. A cell holds something when it has a value type, a formula, a
 * comment, or text; with only a style it is formatting over nothing, as in xlsx.
 */
function readCell(cell: XmlNode, limits: ReadLimits | null): ReadCell | null {
  const type = attr(cell, NS.OFFICE, "value-type") ?? null;
  const formulaAttr = attr(cell, NS.TABLE, "formula");
  const annotation = child(cell, NS.OFFICE, "annotation");
  const text = paragraphs(cell, limits);
  if (type === null && formulaAttr === undefined && annotation === undefined && (text ?? "") === "") return null;

  let value: CellPrimitive = null;
  let seconds: number | null = null;
  let dateHasTime = false;
  switch (type) {
    case "float":
    case "percentage":
    case "currency":
      value = toNumber(attr(cell, NS.OFFICE, "value") ?? "");
      break;
    case "boolean": {
      const b = asciiLower(phpTrim(attr(cell, NS.OFFICE, "boolean-value") ?? ""));
      value = b === "true" || b === "1";
      break;
    }
    case "date": {
      const raw = phpTrim(attr(cell, NS.OFFICE, "date-value") ?? "");
      seconds = dateSeconds(raw);
      dateHasTime = raw.includes("T");
      break;
    }
    case "time": {
      const duration = durationSeconds(attr(cell, NS.OFFICE, "time-value") ?? "");
      seconds = duration === null ? null : duration - UNIX_EPOCH_SERIAL * 86400;
      break;
    }
    case "string": {
      const error = attr(cell, NS.CALCEXT, "value-type") === "error";
      const stored = attr(cell, NS.OFFICE, "string-value");
      value = stored !== undefined && !error ? stored : (text ?? "");
      break;
    }
    default:
      value = text !== null && text !== "" ? text : null;
  }

  let formula: string | null = null;
  let cached: CellPrimitive = null;
  if (formulaAttr !== undefined) {
    const translated = odsFormulaToA1(formulaAttr);
    const literalBoolean = type === "boolean" && /^[ \t\n\r\f\v]*(TRUE|FALSE)\(\)[ \t\n\r\f\v]*$/i.test(translated);
    if (!literalBoolean) {
      formula = translated;
      cached = seconds !== null ? serial(seconds) : value;
      value = null;
      seconds = null;
    }
  }

  let comment: CellComment | null = null;
  if (annotation) {
    const creator = child(annotation, NS.DC, "creator");
    const author = creator ? phpTrim(creator.text) : "";
    comment = new CellComment(paragraphs(annotation, limits) ?? "", author === "" ? null : author);
  }

  const currency = attr(cell, NS.OFFICE, "currency");
  return {
    value,
    formula,
    cached,
    type,
    currency: currency !== undefined ? phpTrim(currency) : null,
    dateHasTime,
    comment,
    seconds,
  };
}

/** `office:value` as the xlsx reader coerces `<v>`. */
function toNumber(raw: string): number | null {
  const s = phpTrim(raw);
  if (s === "") return null;
  if (/^-?\d+$/.test(s)) return parseInt(s, 10);
  return phpIsNumeric(s) ? Number(s) : null;
}

/** `office:date-value` -> whole seconds since the Unix epoch, in UTC. */
function dateSeconds(raw: string): number | null {
  const m = /^(-?\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(\.\d+)?)?)?(Z|[+-]\d{2}:?\d{2})?$/.exec(raw);
  if (!m) return null;

  const days = daysFromCivil(parseInt(m[1]!, 10), parseInt(m[2]!, 10), parseInt(m[3]!, 10));
  let seconds = days * 86400 + phpInt(m[4] ?? "0") * 3600 + phpInt(m[5] ?? "0") * 60 + phpInt(m[6] ?? "0");
  const fraction = m[7] !== undefined && m[7] !== "" ? Number("0" + m[7]) : 0;

  const zone = m[8] ?? "";
  if (zone !== "" && zone !== "Z") {
    const digits = zone.slice(1).replace(":", "");
    const offset = phpInt(digits.slice(0, 2)) * 3600 + phpInt(digits.slice(2, 4)) * 60;
    seconds -= zone[0] === "-" ? -offset : offset;
  }

  return seconds + Math.round(fraction);
}

/** `office:time-value` (`PT10H30M00S`, `P1DT2H`, `-PT1H`) -> whole seconds. */
function durationSeconds(raw: string): number | null {
  const m = /^(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?$/.exec(phpTrim(raw));
  if (!m) return null;

  const total =
    phpInt(m[2] ?? "0") * 86400 + phpInt(m[3] ?? "0") * 3600 + phpInt(m[4] ?? "0") * 60 + (m[5] ? Number(m[5]) : 0);
  const seconds = Math.round(total);
  return m[1] === "-" ? -seconds : seconds;
}

/** Days since 1970-01-01 in the proleptic Gregorian calendar (Hinnant's algorithm). */
function daysFromCivil(year: number, month: number, day: number): number {
  year -= month <= 2 ? 1 : 0;
  const era = Math.trunc((year >= 0 ? year : year - 399) / 400);
  const yoe = year - era * 400;
  const doy = Math.trunc((153 * (month + (month > 2 ? -3 : 9)) + 2) / 5) + day - 1;
  const doe = yoe * 365 + Math.trunc(yoe / 4) - Math.trunc(yoe / 100) + doy;
  return era * 146097 + doe - 719468;
}

/** Unix seconds -> spreadsheet serial. */
function serial(seconds: number): number {
  return (seconds + UNIX_EPOCH_SERIAL * 86400) / 86400;
}

/** PHP `gmdate('Y-m-d')` / `gmdate('Y-m-d\TH:i:s\Z')`. */
function isoFromSeconds(seconds: number, withTime: boolean): string {
  const d = new Date(seconds * 1000);
  const pad = (n: number, width = 2): string => String(n).padStart(width, "0");
  const date = `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  if (!withTime) return date;
  return `${date}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}Z`;
}

/**
 * The table the document opens on, by name: the `ActiveTable` item of the first
 * entry of the `Views` map in settings.xml's `ooo:view-settings`, as LibreOffice
 * writes it. Null when the part does not say. Mirrors PHP
 * `OdsReader::activeTable` (CC-fancy-0050).
 */
function activeTable(xml: string): string | null {
  const doc = parseXml(xml, { namespaces: true });
  const settings = child(doc, NS.OFFICE, "settings");
  const view = configNamed(settings, "config-item-set", "ooo:view-settings");
  const views = configNamed(view, "config-item-map-indexed", "Views");
  const entry = child(views, NS.CONFIG, "config-item-map-entry");
  const item = configNamed(entry, "config-item", "ActiveTable");
  return item === undefined ? null : ownText(item);
}

/** The first `config:<element>` child whose `config:name` is `name`. */
function configNamed(parent: XmlNode | null | undefined, element: string, name: string): XmlNode | undefined {
  return parent?.children.find((c) => c.ns === NS.CONFIG && c.name === element && attr(c, NS.CONFIG, "name") === name);
}

function readMeta(xml: string): Record<string, string> {
  const doc = parseXml(xml, { namespaces: true });
  const meta = child(doc, NS.OFFICE, "meta");
  if (!meta) return {};

  const out: Record<string, string> = {};
  const creator = child(meta, NS.META, "initial-creator") ?? child(meta, NS.DC, "creator");
  if (creator && phpTrim(creator.text) !== "") out["creator"] = phpTrim(creator.text);
  const created = child(meta, NS.META, "creation-date");
  if (created && phpTrim(created.text) !== "") {
    const value = phpTrim(created.text);
    // ODF dates carry no zone unless one is written; the schema's are UTC.
    out["created"] = /(Z|[+-]\d{2}:?\d{2})$/.test(value) ? value : value + "Z";
  }
  return out;
}
