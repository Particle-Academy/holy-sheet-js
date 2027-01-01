import {
  type Any,
  type Obj,
  asciiUpper,
  entriesOf,
  get,
  has,
  isArr,
  isEmptyArr,
  isIndexKey,
  letter,
  parseAddress,
  phpInt,
  phpInteger,
  phpString,
  phpTrim,
  valuesOf,
} from "./php";
import { SheetOpSchema } from "./sheet-op-schema";
import { retarget } from "./sheet-references";
import { type Dropped, StoredResults } from "./stored-results";
import { ChartRange } from "../workbook/chart-range";

/**
 * Apply `SheetOpSchema` ops to a Holy Sheet schema, returning a new schema.
 * Mirrors PHP `HolySheet\Ops\SheetReducer`, op for op.
 *
 * Pure: the input is never modified. An op naming a sheet or cell that is not
 * there is skipped, as fancy-sheets' `reduceWorkbook` skips an unknown sheet, so
 * a replayed history degrades rather than throws. Unchanged parts of the input
 * are shared with the result rather than copied, as in any immutable reducer:
 * nothing here mutates either, but a caller that mutates a result in place
 * reaches into the input too.
 *
 * `set_cell`, `set_range` and `set_workbook` keep fancy-sheets' shapes and
 * semantics — a `set_cell` without `formula` clears the formula and keeps the
 * format and comment; a null write to an absent cell does nothing — so the same
 * ops can drive a live `useSheetSync` session. Everything else is holy-sheet's:
 * the structure fancy-sheets has no op for (sheets, rows, columns, merges, widths,
 * panes, meta) and the cell parts it does not carry (`computedValue`, `format`,
 * `comment`).
 *
 * Row/column ops move cells (including comments), merges, column widths,
 * hidden indexes, row heights, explicit chart anchors and validation targets.
 * Frozen panes and unknown fields stay unchanged. Formulas, chart sources,
 * validation sources, defined names and table refs are not rewritten.
 *
 * A sheet is only known by its name, so `rename_sheet` and `remove_sheet` do
 * change what names it: see `sheet-references.ts`.
 *
 * A formula's stored result goes when the ops changed something it depends on,
 * unless they brought its new one: see `stored-results.ts`. That is decided
 * once, after the whole list, because a diff may carry a result before the
 * input it was computed from.
 */
export const SheetReducer = {
  /** Sheet keys the granular ops address. A sheet with any other key is authored form. */
  CELL_FORM_KEYS: ["name", "cells", "mergedRegions", "columnWidths", "frozenRows", "frozenCols"] as readonly string[],

  applyAll(schema: Any, ops: readonly Any[]): Any {
    return settled(schema, ops)[0];
  },

  apply(schema: Any, op: Any): Any {
    return settled(schema, [op])[0];
  },
};

/** `SheetReducer.applyAll()`, and which stored results it dropped. For `sheet-diff.ts`. */
export function settled(schema: Any, ops: readonly Any[]): [Any, Dropped[]] {
  const results = new StoredResults(schema);
  return results.settle(replay(schema, ops, results));
}

/** The ops alone, every stored result left as it is. For `sheet-diff.ts`. */
export function replay(schema: Any, ops: readonly Any[], results: StoredResults | null = null): Any {
  for (let i = 0, end = 0; i < ops.length; i = end) {
    end = i + 1;

    // Consecutive writes to one sheet share one copy of its cells. A copy for
    // each write made a long diff quadratic.
    if (get(ops[i], "type") === "set_cell") {
      while (end < ops.length && get(ops[end], "type") === "set_cell" && get(ops[end], "sheet") === get(ops[i], "sheet")) {
        end++;
      }
    }

    schema = step(schema, ops[i], results, ops.slice(i, end));
  }
  return schema;
}

/** `run` is `op` and the `set_cell`s on its sheet right after it. */
function step(schema: Any, op: Any, results: StoredResults | null, run: readonly Any[]): Any {
  const type = get(op, "type");

  // A string naming an op type, compared strictly (PHP 2.3.2, where a loose
  // `switch` let `type: true` remove a sheet). This port's switch was strict.
  if (typeof type !== "string" || !(SheetOpSchema.TYPES as readonly string[]).includes(type)) {
    return schema;
  }

  if (type === "set_workbook") {
    if (!isArr(get(op, "data"))) {
      return schema;
    }
    results?.start(op.data);
    return op.data;
  }

  if (type === "set_meta") {
    const out: Obj = { ...schema };
    if (get(op, "meta") === null) {
      delete out["meta"];
    } else {
      out["meta"] = op.meta;
    }
    return out;
  }

  let sheets: Any[] = isArr(get(schema, "sheets")) ? valuesOf(schema.sheets) : [];

  if (type === "add_sheet") {
    if (!isArr(get(op, "sheet"))) {
      return schema;
    }
    const given = has(op, "index") ? phpInteger(op.index) : sheets.length;
    if (given === null) {
      return schema;
    }
    const index = Math.max(0, Math.min(sheets.length, given));
    sheets.splice(index, 0, op.sheet);
    results?.added(index, op.sheet);
    return { ...schema, sheets };
  }

  const at = find(sheets, phpString(get(op, "sheet") ?? ""));

  if (at === null) {
    return schema;
  }

  // Positions and counts are ints or digit strings (PHP 2.3.3). A present
  // value that is neither skips the op: `(int)` read junk as 0, which moved a
  // sheet to the front, inserted one there, or unfroze panes.
  run = run.filter((write) => POSITION_FIELDS.every((field) => !has(write, field) || phpInteger(write[field]) !== null));
  if (run.length === 0) {
    return schema;
  }

  switch (type) {
    case "remove_sheet":
      schema = retarget({ ...schema, sheets }, at, null);
      sheets = schema.sheets;
      sheets.splice(at, 1);
      results?.removed(at);
      break;

    case "rename_sheet": {
      const name = phpString(get(op, "name") ?? sheets[at].name);
      sheets = results?.renamed(sheets, at, name) ?? sheets;
      schema = retarget({ ...schema, sheets }, at, name);
      sheets = schema.sheets;
      sheets[at] = { ...sheets[at], name };
      break;
    }

    case "move_sheet": {
      const [moved] = sheets.splice(at, 1);
      const to = Math.max(0, Math.min(sheets.length, phpInteger(get(op, "toIndex") ?? at) ?? at));
      sheets.splice(to, 0, moved);
      results?.moved(at, to);
      break;
    }

    case "replace_sheet":
      if (isArr(get(op, "data"))) {
        sheets[at] = op.data;
        results?.replaced(at, op.data);
      }
      break;

    case "set_merged_regions":
      sheets[at] = setOrUnset(sheets[at], "mergedRegions", get(op, "mergedRegions") ?? [], EMPTY);
      break;

    case "set_column_widths":
      sheets[at] = setOrUnset(sheets[at], "columnWidths", get(op, "columnWidths") ?? [], EMPTY);
      break;

    case "set_frozen":
      sheets[at] = setOrUnset(sheets[at], "frozenRows", phpInteger(get(op, "rows") ?? 0) ?? 0, 0);
      sheets[at] = setOrUnset(sheets[at], "frozenCols", phpInteger(get(op, "cols") ?? 0) ?? 0, 0);
      break;

    case "set_cell":
      sheets[at] = setCells(sheets[at], run);
      results?.wrote(at, run);
      break;

    case "set_range": {
      const writes = rangeWrites(op);
      sheets[at] = setCells(sheets[at], writes);
      results?.wrote(at, writes);
      break;
    }

    case "clear_cell": {
      const address = asciiUpper(phpTrim(phpString(get(op, "address") ?? "")));
      const cells = sheets[at].cells;
      // PHP's `unset($sheet['cells'][$address])` creates nothing when the key is absent.
      if (isArr(cells) && !Array.isArray(cells) && has(cells, address)) {
        const copy: Obj = { ...cells };
        delete copy[address];
        sheets[at] = { ...sheets[at], cells: copy };
      }
      break;
    }

    case "insert_rows":
    case "delete_rows":
    case "insert_columns":
    case "delete_columns": {
      const start = position(op, "at");
      const count = Math.max(0, position(op, "count"));
      const delta = type.startsWith("insert") ? count : -count;
      const shift = (sheet: Obj): Obj => (type.endsWith("rows") ? shiftRows : shiftColumns)(sheet, start, delta);
      sheets[at] = shift(sheets[at]);
      results?.shifted(at, shift);
      break;
    }

    default:
      return schema;
  }

  results?.touch();
  return { ...schema, sheets };
}

/** Op fields that hold a position or a count. */
const POSITION_FIELDS = ["index", "toIndex", "rows", "cols", "at", "count"] as const;

/** PHP `self::integer($op[$key] ?? 0) ?? 0`, for a field the guard in apply() has checked. */
function position(op: Obj, key: string): number {
  return phpInteger(get(op, key) ?? 0) ?? 0;
}

/** The `[]` a map or list key is removed at. */
const EMPTY = Symbol("empty");

function find(sheets: Any[], name: string): number | null {
  for (let i = 0; i < sheets.length; i++) {
    if (get(sheets[i], "name") === name) {
      return i;
    }
  }
  return null;
}

function setOrUnset(sheet: Obj, key: string, value: Any, empty: typeof EMPTY | 0): Obj {
  const out: Obj = { ...sheet };
  if (value === null || (empty === EMPTY ? isEmptyArr(value) : value === empty)) {
    delete out[key];
  } else {
    out[key] = value;
  }
  return out;
}

/**
 * fancy-sheets' `set_cell`, plus the parts of a cell it does not carry.
 *
 * - `value` is written; `formula` and `computedValue` are REPLACED — absent
 *   in the op means absent in the cell, as fancy-sheets clears `formula`.
 * - `format` and `comment` are KEPT when the op omits them, replaced when it
 *   carries one, and removed when it carries null.
 * - A null write to an absent cell, carrying nothing else, does nothing.
 */
function setCells(sheet: Obj, writes: readonly Any[]): Obj {
  const cells: Obj = isArr(get(sheet, "cells")) ? { ...sheet.cells } : {};
  let wrote = false;

  for (const op of writes) {
    wrote = writeCell(cells, op) || wrote;
  }

  return wrote ? { ...sheet, cells } : sheet;
}

/** Into `cells`, which is the caller's own copy. False when the op does nothing. */
function writeCell(cells: Obj, op: Obj): boolean {
  // Trimmed as it is validated (PHP 2.3.2): `" a1 "` is A1, not a key of its own.
  const address = asciiUpper(phpTrim(phpString(get(op, "address") ?? "")));

  if (parseAddress(address) === null) {
    return false;
  }

  const existing = get(cells, address);
  const value = get(op, "value");

  const carries = (key: string): boolean => has(op, key) && op[key] !== null;

  if (
    existing === null &&
    value === null &&
    !carries("formula") &&
    !carries("computedValue") &&
    !carries("format") &&
    !carries("comment")
  ) {
    return false;
  }

  // `value` is optional in a CellData ({"formula": "SUM(A1:A3)"} is a whole
  // cell), so an op without one writes a cell without one.
  const cell: Obj = has(op, "value") ? { value } : {};

  for (const key of ["formula", "computedValue"]) {
    if (carries(key)) {
      cell[key] = op[key];
    }
  }

  for (const key of ["format", "comment"]) {
    if (has(op, key)) {
      if (op[key] !== null) {
        cell[key] = op[key];
      }
    } else if (isArr(existing) && has(existing, key)) {
      cell[key] = existing[key];
    }
  }

  if (Object.keys(cell).length === 0) {
    delete cells[address];
  } else {
    cells[address] = cell;
  }

  return true;
}

/**
 * fancy-sheets' `set_range`: values row-major from `start`, each written as a
 * `set_cell` with no formula. `end` is accepted and, as there, not read.
 */
function rangeWrites(op: Obj): Obj[] {
  const start = parseAddress(phpString(get(op, "start") ?? ""));

  if (start === null || !isArr(get(op, "values"))) {
    return [];
  }

  const [col0, row0] = start;

  return valuesOf(op.values).flatMap((row: Any, r: number) =>
    valuesOf(isArr(row) ? row : []).map((value, c) => ({
      address: letter(col0 + c) + String(row0 + r),
      value: value === undefined ? null : value,
    })),
  );
}

/** Insert (`delta` > 0) or delete (`delta` < 0) rows at 1-based row `at`. */
function shiftRows(sheet: Obj, at: number, delta: number): Obj {
  if (at < 1 || delta === 0) {
    return sheet;
  }

  sheet = remapCells(sheet, (col, row) => {
    if (row < at) {
      return [col, row];
    }
    if (delta < 0 && row < at - delta) {
      return null;
    }
    return [col, row + delta];
  });

  return remapMerges(remapPositions(sheet, "row", at, delta), "row", at, delta);
}

/** Insert or delete columns at 1-based column `at` (A = 1). */
function shiftColumns(sheet: Obj, at: number, delta: number): Obj {
  if (at < 1 || delta === 0) {
    return sheet;
  }

  sheet = remapCells(sheet, (col, row) => {
    const number = col + 1;
    if (number < at) {
      return [col, row];
    }
    if (delta < 0 && number < at - delta) {
      return null;
    }
    return [col + delta, row];
  });

  if (isArr(get(sheet, "columnWidths"))) {
    const widths = new Map<number, Any>();
    for (const [index, width] of entriesOf(sheet.columnWidths)) {
      // A key that is not a column index is dropped (PHP 2.3.2), not read as
      // column 0: `(int) "abc"` overwrote column A's width.
      if (!isIndexKey(index)) {
        continue;
      }
      const i = phpInt(index);
      const number = i + 1;
      if (number < at) {
        widths.set(i, width);
      } else if (delta > 0 || number >= at - delta) {
        widths.set(i + delta, width);
      }
    }
    // ksort
    const sorted: Obj = {};
    for (const [index, width] of [...widths.entries()].sort((x, y) => x[0] - y[0])) {
      sorted[index] = width;
    }
    sheet = setOrUnset(sheet, "columnWidths", sorted, EMPTY);
  }

  return remapMerges(remapPositions(sheet, "col", at, delta), "col", at, delta);
}

/**
 * Move a 1-based span [start, end] for an insert or delete at `at`. Null when a
 * delete removes the whole span; a span the delete cuts into shrinks.
 */
function shiftSpan(start: number, end: number, at: number, delta: number): [number, number] | null {
  if (delta > 0) {
    return [start >= at ? start + delta : start, end >= at ? end + delta : end];
  }

  const last = at - delta - 1; // the last deleted index
  const newStart = start < at ? start : start > last ? start + delta : at;
  const newEnd = end < at ? end : end > last ? end + delta : at - 1;

  return newEnd < newStart ? null : [newStart, newEnd];
}

function remapCells(sheet: Obj, move: (col: number, row: number) => [number, number] | null): Obj {
  if (!isArr(get(sheet, "cells"))) {
    return sheet;
  }

  const placed: [number, number, string, Any][] = [];

  for (const [address, cell] of entriesOf(sheet.cells)) {
    const parsed = parseAddress(address);

    if (parsed === null) {
      continue;
    }

    const to = move(parsed[0], parsed[1]);

    if (to !== null) {
      placed.push([to[1], to[0], letter(to[0]) + String(to[1]), cell]);
    }
  }

  // Row-major, the order describe() reads cells in. Array#sort is stable, as PHP 8's usort is.
  placed.sort((x, y) => x[0] - y[0] || x[1] - y[1]);

  const cells: Obj = {};
  for (const [, , address, cell] of placed) {
    cells[address] = cell;
  }

  return { ...sheet, cells };
}

function shiftedIndex(number: number, at: number, delta: number): number | null {
  if (number < at) return number;
  return delta < 0 && number < at - delta ? null : number + delta;
}

/** Positions only; source references deliberately stay as supplied by the app. */
function remapPositions(sheet: Obj, axis: "row" | "col", at: number, delta: number): Obj {
  sheet = { ...sheet };
  const hidden = axis === "row" ? "hiddenRows" : "hiddenColumns";
  const base = axis === "row" ? 0 : 1;
  if (Array.isArray(sheet[hidden])) {
    const indexes: Any[] = [];
    for (const index of sheet[hidden]) {
      if (!Number.isInteger(index)) indexes.push(index);
      else {
        const to = shiftedIndex(index + base, at, delta);
        if (to !== null) indexes.push(to - base);
      }
    }
    sheet = setOrUnset(sheet, hidden, indexes, EMPTY);
  }
  if (axis === "row" && isArr(sheet.rowHeights)) {
    const heights: Obj = {};
    for (const [index, height] of entriesOf(sheet.rowHeights)) {
      if (!isIndexKey(index)) Object.defineProperty(heights, index, { value: height, writable: true, configurable: true, enumerable: true });
      else {
        const to = shiftedIndex(phpInt(index), at, delta);
        if (to !== null) heights[to] = height;
      }
    }
    sheet = setOrUnset(sheet, "rowHeights", heights, EMPTY);
  }
  if (isArr(sheet.charts)) {
    const charts: Obj = Array.isArray(sheet.charts) ? sheet.charts.slice() : { ...sheet.charts };
    for (const [i, chart] of entriesOf(charts)) {
      const position = get(chart, "position");
      if (!isArr(position) || typeof position.from !== "string" || typeof position.to !== "string") continue;
      const from = parseAddress(position.from);
      const to = parseAddress(position.to);
      if (!from || !to || from[0] >= to[0] || from[1] >= to[1]) continue;
      let a = axis === "row" ? from[1] : from[0] + 1;
      let b = axis === "row" ? to[1] : to[0] + 1;
      const whole = delta < 0 && a >= at && a < at - delta && b >= at && b < at - delta;
      if (whole) {
        const limit = axis === "row" ? 1048576 : 16384;
        const span = Math.min(b - a, limit - 1);
        a = Math.max(1, Math.min(at, limit - span));
        b = a + span;
      } else {
        // Rectangle corners, rather than inclusive cell-range endpoints.
        a = shiftedIndex(a, at, delta) ?? at;
        b = Math.max(a + 1, shiftedIndex(b, at, delta) ?? at);
      }
      if (axis === "row") { from[1] = a; to[1] = b; }
      else { from[0] = a - 1; to[0] = b - 1; }
      charts[i] = { ...chart, position: { ...position, from: letter(from[0]) + from[1], to: letter(to[0]) + to[1] } };
    }
    sheet.charts = charts;
  }
  if (Array.isArray(sheet.dataValidations)) {
    const rules: Any[] = [];
    for (const rule of sheet.dataValidations) {
      const ref = get(rule, "range");
      const range = typeof ref === "string" && !ref.includes("!") ? ChartRange.parse(ref, "") : null;
      if (!range) { rules.push(rule); continue; }
      const span = axis === "row" ? shiftSpan(range.r1, range.r2, at, delta) : shiftSpan(range.c1 + 1, range.c2 + 1, at, delta);
      if (!span) continue;
      const from = letter(axis === "col" ? span[0] - 1 : range.c1) + (axis === "row" ? span[0] : range.r1);
      const to = letter(axis === "col" ? span[1] - 1 : range.c2) + (axis === "row" ? span[1] : range.r2);
      rules.push({ ...rule, range: from === to ? from : from + ":" + to });
    }
    sheet = setOrUnset(sheet, "dataValidations", rules, EMPTY);
  }
  return sheet;
}

function remapMerges(sheet: Obj, axis: "row" | "col", at: number, delta: number): Obj {
  if (!isArr(get(sheet, "mergedRegions"))) {
    return sheet;
  }

  const regions: Any[] = [];

  for (const region of valuesOf(sheet.mergedRegions)) {
    const start = parseAddress(phpString(get(region, "start") ?? ""));
    const end = parseAddress(phpString(get(region, "end") ?? ""));

    if (start === null || end === null) {
      regions.push(region);
      continue;
    }

    if (axis === "row") {
      const moved = shiftSpan(start[1], end[1], at, delta);
      if (moved === null) {
        continue;
      }
      regions.push({ start: letter(start[0]) + String(moved[0]), end: letter(end[0]) + String(moved[1]) });
    } else {
      const moved = shiftSpan(start[0] + 1, end[0] + 1, at, delta);
      if (moved === null) {
        continue;
      }
      regions.push({ start: letter(moved[0] - 1) + String(start[1]), end: letter(moved[1] - 1) + String(end[1]) });
    }
  }

  return setOrUnset(sheet, "mergedRegions", regions, EMPTY);
}
