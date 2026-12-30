import { ReadLimitExceeded } from "../exceptions";
import { MOST_CELLS, readAddress } from "./read-limits";

export interface RowsOptions {
  /** `"computed"` (default): a formula gives its cached computedValue. `"formula"`: the formula, with its leading `=`. */
  formulas?: "computed" | "formula";
  /** The most positions the view may hold, padding included. Default: 20,000,000. */
  maxCells?: number;
}

/** The most rows a sheet has in any spreadsheet program. */
const SHEET_ROWS = 1048576;

type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any

/**
 * A read sheet as rows: a list of rows, each a list of values in column order,
 * row 1 and column A at index 0. Mirrors PHP `Reader\RowsView`.
 *
 * A blank row in the middle is `[]`, so indexes are row numbers minus one;
 * trailing blank rows are not padded, and a row stops at its last value. A
 * merged region's value is at its top-left cell only. The view is sized before
 * it is built and refuses past `maxCells` positions.
 */
export function rowsView(sheet: Record<string, unknown>, options: RowsOptions = {}): unknown[][] {
  for (const key of Object.keys(options)) {
    if (key !== "formulas" && key !== "maxCells") throw new Error(`[holy-sheet] unknown rows option: ${key}`);
  }
  const mode = options.formulas ?? "computed";
  if (mode !== "computed" && mode !== "formula") {
    throw new Error('[holy-sheet] rows option formulas must be "computed" or "formula"');
  }
  const maxCells = options.maxCells ?? MOST_CELLS;
  if (!Number.isSafeInteger(maxCells) || maxCells < 1) {
    throw new Error("[holy-sheet] rows option maxCells must be a positive integer");
  }

  const values = new Map<number, Map<number, unknown>>();
  const cells = sheet["cells"];
  if (cells !== null && typeof cells === "object" && !Array.isArray(cells)) {
    for (const [address, cell] of Object.entries(cells as Record<string, unknown>)) {
      const at = readAddress(address);
      if (at === null) continue;
      const [col, row] = at;
      if (row < 1) continue;
      const value = cellValue(cell, mode);
      if (value === null || value === undefined) continue;
      let byCol = values.get(row);
      if (!byCol) values.set(row, (byCol = new Map()));
      byCol.set(col, value);
    }
  }
  dropCovered(values, mergedAreas(sheet["mergedRegions"]));
  if (values.size === 0) return [];

  let size = 0;
  for (const byCol of values.values()) size += maxKey(byCol) + 1;
  const last = maxKey(values);
  // A blank row costs little and counts for nothing, up to where sheets end.
  if (last > SHEET_ROWS) size = Math.max(size, last);
  if (size > maxCells) throw new ReadLimitExceeded("maxCells", maxCells, size, "the rows view would hold");

  const out: unknown[][] = [];
  for (let r = 1; r <= last; r++) {
    const byCol = values.get(r);
    if (!byCol) {
      out.push([]);
      continue;
    }
    const line: unknown[] = new Array(maxKey(byCol) + 1).fill(null);
    for (const [c, v] of byCol) line[c] = v;
    out.push(line);
  }
  return out;
}

function cellValue(cell: unknown, mode: "computed" | "formula"): unknown {
  if (cell === null || typeof cell !== "object" || Array.isArray(cell)) {
    // A bare scalar; a bare "=..." string is a formula, as the writer reads it.
    if (typeof cell === "string" && cell.length > 1 && cell[0] === "=") return mode === "formula" ? cell : null;
    return cell ?? null;
  }
  const c = cell as Any;
  const formula = c.formula;
  if (typeof formula === "string" && formula !== "") {
    if (mode === "formula") return formula[0] === "=" ? formula : "=" + formula;
    return c.computedValue ?? null;
  }
  return c.value ?? null;
}

/** `[left, top, right, bottom]` of a merged region. */
type Area = [left: number, top: number, right: number, bottom: number];

function mergedAreas(regions: unknown): Area[] {
  const out: Area[] = [];
  for (const m of Array.isArray(regions) ? regions : []) {
    const a = m && typeof m.start === "string" ? readAddress(m.start) : null;
    const b = m && typeof m.end === "string" ? readAddress(m.end) : null;
    if (a && b) out.push([Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])]);
  }
  return out;
}

/**
 * Take out every value that lies in a merged region other than at its top-left
 * cell. One pass down the rows that have values, keeping how many regions lie
 * over each column (a Fenwick tree over the columns where one starts or ends):
 * asking every region about every cell took cells x regions steps.
 */
function dropCovered(values: Map<number, Map<number, unknown>>, areas: Area[]): void {
  if (areas.length === 0) return;
  const starts = new Map<string, number>();
  const edges = new Set<number>();
  for (const [left, top, right] of areas) {
    const at = `${left},${top}`;
    starts.set(at, (starts.get(at) ?? 0) + 1);
    edges.add(left).add(right + 1);
  }
  const columns = [...edges].sort((a, b) => a - b);
  const position = new Map(columns.map((column, i) => [column, i + 1]));
  const tree = new Array<number>(columns.length + 1).fill(0);
  const add = (column: number, by: number): void => {
    for (let i = position.get(column)!; i < tree.length; i += i & -i) tree[i]! += by;
  };
  const over = (column: number): number => {
    let low = 0;
    let high = columns.length;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (columns[middle]! <= column) low = middle + 1;
      else high = middle;
    }
    let count = 0;
    for (let i = low; i > 0; i -= i & -i) count += tree[i]!;
    return count;
  };

  const opening = [...areas].sort((a, b) => a[1] - b[1]);
  const closing = [...areas].sort((a, b) => a[3] - b[3]);
  let opened = 0;
  let closed = 0;
  for (const row of [...values.keys()].sort((a, b) => a - b)) {
    for (; opened < opening.length && opening[opened]![1] <= row; opened++) {
      add(opening[opened]![0], 1);
      add(opening[opened]![2] + 1, -1);
    }
    for (; closed < closing.length && closing[closed]![3] < row; closed++) {
      add(closing[closed]![0], -1);
      add(closing[closed]![2] + 1, 1);
    }
    const byCol = values.get(row)!;
    for (const column of [...byCol.keys()]) {
      if (over(column) > (starts.get(`${column},${row}`) ?? 0)) byCol.delete(column);
    }
    if (byCol.size === 0) values.delete(row);
  }
}

/** The largest key, without spreading a million keys into one call. */
function maxKey(map: Map<number, unknown>): number {
  let max = -1;
  for (const k of map.keys()) if (k > max) max = k;
  return max;
}
