import { Dependents, OFF_GRID, SOMEWHERE, position } from "./dependents";
import { HIDDEN, LAST_COLUMN, LAST_ROW, LOOK, PLACE, UNKNOWN, formulaInputs, readsLooks } from "./formula-inputs";
import { type Any, type Obj, asciiUpper, entriesOf, get, has, isArr, isEmptyArr, parseAddress, phpString, phpTrim, valuesOf } from "./php";
import { SheetDiff } from "./sheet-diff";
import { retarget } from "./sheet-references";

/** Keys of a sheet that put cells at addresses of their own. */
const AUTHORED = ["columns", "rows", "totals", "insert"];

/** A dropped result: the sheet's index, and the address, or null for a cell of its `rows`. */
export type Dropped = [number, string | null];

/** A formula cell: its key in `cells` (`row` null), or its row and key in `rows`. */
interface Formula {
  key: string;
  row: string | null;
  cell: Any;
  text: string;
}

/** What a change consists of. */
interface Change {
  any: boolean;
  hidden: boolean;
  sheets: Set<number>;
  cells: Map<number, number[]>;
}
const nothing = (): Change => ({ any: false, hidden: false, sheets: new Set(), cells: new Map() });

const lower = (name: string): string => name.toLowerCase();

/**
 * Drops the stored result of every formula a list of ops made wrong, or may
 * have. Mirrors PHP `HolySheet\Ops\StoredResults`.
 *
 * The workbook before the list is compared with the one after it, cell by cell
 * at the same address, so it does not matter which op did what or in which
 * order: a row insert that moves an input away is a change like any other. What
 * reads a changed cell, directly or through other formulas, loses its result.
 * No result is ever computed here.
 *
 * `SheetReducer` says what happened to whole sheets, which a comparison cannot
 * tell, and which results came with the ops. Those stay. There is one limit to
 * that: a result that came inside a whole sheet belongs to that sheet as it
 * came, so it goes when a later op changes that sheet under it.
 *
 * When what a formula reads cannot be told (`formula-inputs.ts`), it counts as
 * reading whatever changed: a missing result is calculated again when the file
 * is opened, a wrong one is believed.
 */
export class StoredResults {
  /** The sheets before, renamed as the ops renamed them. One that was removed is a hole. */
  private before: Map<number, Any> = new Map();
  /** By sheet: which of `before` it is. */
  private origin: (number | null)[] = [];
  /** By sheet: the addresses whose result an op brought (true), or a rename dropped (false). */
  private given: Obj[] = [];
  /** By sheet: as it came, when an op brought it whole. */
  private came: Any[] = [];
  /** A sheet was added, removed, renamed or moved. */
  private rearranged = false;
  /** Names were ambiguous on the way, so no reference can be followed. */
  private ambiguous = false;
  private touched = false;

  constructor(schema: Any) {
    this.start(schema);
  }

  /** A new workbook, which brings its own results. */
  start(schema: Any): void {
    const sheets: Any[] = isArr(get(schema, "sheets")) ? valuesOf(schema.sheets) : [];
    this.before = new Map(sheets.map((sheet, i) => [i, sheet]));
    this.origin = sheets.map((_, i) => i);
    this.given = sheets.map(() => ({}));
    this.came = sheets.map(() => null);
    this.rearranged = this.ambiguous = this.touched = false;
  }

  touch(): void {
    this.touched = true;
  }

  added(at: number, sheet: Any): void {
    this.origin.splice(at, 0, null);
    this.given.splice(at, 0, {});
    this.came.splice(at, 0, sheet);
    this.rearranged = this.touched = true;
  }

  removed(at: number): void {
    const origin = this.origin[at]!;
    if (origin !== null) this.before.delete(origin);
    for (const list of [this.origin, this.given, this.came]) list.splice(at, 1);
    this.rearranged = true;
  }

  moved(at: number, to: number): void {
    for (const list of [this.origin, this.given, this.came] as Any[][]) {
      const [moved] = list.splice(at, 1);
      list.splice(to, 0, moved);
    }
    this.rearranged = true;
  }

  replaced(at: number, sheet: Any): void {
    this.given[at] = {};
    this.came[at] = sheet;
  }

  /** `writes` are `set_cell` ops. */
  wrote(at: number, writes: readonly Any[]): void {
    const given = this.given[at]!;
    for (const op of writes) {
      const address = asciiUpper(phpTrim(phpString(get(op, "address") ?? "")));
      if (result(op) !== null) given[address] = true;
      else delete given[address];
    }
  }

  shifted(at: number, shift: (sheet: Obj) => Obj): void {
    this.given[at] = shift({ cells: this.given[at] }).cells;
  }

  /**
   * Before a sheet is renamed. A rename takes the references to the sheet along,
   * so the sheets before get it too and nothing looks changed. What already
   * named the new name read nothing until now: its result goes.
   */
  renamed(sheets: Any[], at: number, name: string): Any[] {
    this.rearranged = true;
    const from = lower(phpString(sheets[at].name));
    const to = lower(name);

    if (name === "") this.ambiguous = true;
    sheets.forEach((sheet, i) => {
      const other = get(sheet, "name");
      if (i !== at && typeof other === "string" && [from, to].includes(lower(other))) this.ambiguous = true;
    });

    if (from !== to && !this.ambiguous) {
      const wrong: [number, Formula][] = [];
      sheets.forEach((sheet, i) =>
        eachFormula(sheet, (formula) => {
          if (formula.text.includes("!") && this.isStored(i, formula) && formulaInputs(formula.text).ranges.some((r) => r[0] === to)) {
            wrong.push([i, formula]);
            if (formula.row === null) this.given[i]![formula.key] = false;
          }
        }),
      );
      sheets = withoutResults(sheets, wrong);
    }

    const origin = this.origin[at]!;
    if (origin !== null) {
      const keys = [...this.before.keys()];
      const index = keys.indexOf(origin);
      const list: Any[] = retarget({ sheets: [...this.before.values()] }, index, name).sheets.slice();
      list[index] = { ...list[index], name };
      this.before = new Map(keys.map((key, i) => [key, list[i]]));
    }

    return sheets;
  }

  /** The workbook without the results the ops made wrong, and where those were. */
  settle(schema: Any): [Any, Dropped[]] {
    const [out, dropped] = this.compared(schema);
    this.given.forEach((given, i) => {
      for (const [address, brought] of Object.entries(given)) {
        if (!brought && formulaOf(get(get(out.sheets[i], "cells"), address)) !== null) dropped.push([i, address]);
      }
    });
    return [out, dropped];
  }

  private compared(schema: Any): [Any, Dropped[]] {
    if (!this.touched || !isArr(get(schema, "sheets"))) return [schema, []];

    const sheets: Any[] = valuesOf(schema.sheets);
    let stored = false;
    let looks = false;
    let count = 0;
    sheets.forEach((sheet, i) =>
      eachFormula(sheet, (formula) => {
        count++;
        stored ||= this.isStored(i, formula);
        looks ||= readsLooks(formula.text);
      }),
    );
    if (!stored) return [schema, []];

    const slots = this.slots(sheets.entries());
    const [change, sheetCount] = this.change(sheets, slots);
    const later = nothing();
    this.came.forEach((came, i) => {
      if (came !== null) compare(came, sheets[i], i, later);
    });
    if (!looks && !this.ambiguous && !change.any && !change.hidden && !later.any) return [schema, []];

    const graph = new Dependents(slots, sheetCount, definedNames(schema), 200_000 + 16 * count);
    const results: [number, number, Formula][] = [];
    const moved: number[] = [];

    sheets.forEach((sheet, i) => {
      eachFormula(sheet, (formula) => {
        const at = formula.row === null ? parseAddress(formula.key) : null;
        const where = formula.row !== null ? SOMEWHERE : at !== null && onGrid(at) ? position(at[0] + 1, at[1]) : OFF_GRID;
        const node = graph.add(i, where, formula.text);
        if (graph.flags(node) & PLACE && formula.row === null && !this.inPlace(i, formula)) moved.push(node);
        if (this.isStored(i, formula)) results.push([node, i, formula]);
      });
      if (isArr(get(sheet, "totals")) && !isEmptyArr(sheet.totals)) graph.addWholeSheet(i);
    });

    const flags = (change.any ? UNKNOWN : 0) | (change.hidden ? HIDDEN : 0) | LOOK;
    const wrong = graph.of(flags, moved, change.sheets, change.cells);
    const wrongLater = later.any ? graph.of(UNKNOWN, moved, later.sheets, later.cells) : null;

    const dropped = results
      .filter(([node, i]) =>
        this.came[i] !== null ? wrongLater !== null && (this.ambiguous || wrongLater[node] === 1) : this.ambiguous || wrong[node] === 1,
      )
      .map(([, i, formula]): [number, Formula] => [i, formula]);
    if (dropped.length === 0) return [schema, []];

    return [{ ...schema, sheets: withoutResults(sheets, dropped) }, dropped.map(([i, { key, row }]) => [i, row === null ? key : null])];
  }

  /** Whether the formula has a result that no op brought by itself. */
  private isStored(sheet: number, { key, row, cell }: Formula): boolean {
    return result(cell) !== null && !(row === null && has(this.given[sheet], key));
  }

  /**
   * The number of each sheet by its name in lower case. Of two with one name a
   * formula reads the first, and nothing is certain.
   */
  private slots(sheets: Iterable<[number, Any]>): Map<string, number> {
    const slots = new Map<string, number>();
    for (const [i, sheet] of sheets) {
      const name = get(sheet, "name");
      if (typeof name !== "string") continue;
      if (slots.has(lower(name))) this.ambiguous = true;
      else slots.set(lower(name), i);
    }
    return slots;
  }

  /**
   * What is not as it was before the ops. Gives every sheet that is gone a
   * number in `slots`, and returns how many numbers there are.
   */
  private change(sheets: Any[], slots: Map<string, number>): [Change, number] {
    const before = this.slots(this.before);
    const change = nothing();
    change.any = this.rearranged;

    sheets.forEach((sheet, i) => {
      const origin = this.origin[i]!;
      const name = get(sheet, "name");
      if (origin === null || (typeof name === "string" && before.get(lower(name)) !== origin)) {
        change.any = true;
        change.sheets.add(i);
      } else {
        compare(this.before.get(origin), sheet, i, change);
      }
    });

    let next = sheets.length;
    for (const name of before.keys()) {
      if (!slots.has(name)) {
        change.any = true;
        change.sheets.add(next);
        slots.set(name, next++);
      }
    }

    return [change, next];
  }

  /** Whether a formula at this address, with this result, was there before the ops. */
  private inPlace(sheet: number, { key, cell }: Formula): boolean {
    const origin = this.origin[sheet]!;
    const was = this.came[sheet] ?? (origin === null ? null : this.before.get(origin));
    return equal(get(get(was, "cells"), key), cell);
  }
}

function compare(a: Any, b: Any, sheet: number, change: Change): void {
  if (a === b) return;
  if (!alike(a, b, AUTHORED)) {
    change.any = true;
    change.sheets.add(sheet);
    return;
  }
  if (!alike(a, b, ["hiddenRows", "rowHeights"])) change.hidden = true;

  const cellsA = get(a, "cells");
  const cellsB = get(b, "cells");
  if (cellsA === cellsB) return;
  const changed = (address: string): void => {
    const at = parseAddress(address);
    if (at === null) return;
    change.any = true;
    if (!onGrid(at)) return;
    const positions = change.cells.get(sheet);
    if (positions === undefined) change.cells.set(sheet, [position(at[0] + 1, at[1])]);
    else positions.push(position(at[0] + 1, at[1]));
  };

  for (const [address, cell] of entriesOf(cellsB)) {
    const was = get(cellsA, address);
    if (was !== cell && !equal(was, cell)) changed(address);
  }
  for (const [address, was] of entriesOf(cellsA)) {
    if (get(cellsB, address) === null && !equal(was, null)) changed(address);
  }
}

function alike(a: Any, b: Any, keys: readonly string[]): boolean {
  return keys.every((key) => {
    const x = get(a, key) ?? [];
    const y = get(b, key) ?? [];
    try {
      return x === y || SheetDiff.same(x, y);
    } catch {
      return false;
    }
  });
}

/** Whether two cells hold the same, as a formula sees them: their look does not count. */
function equal(a: Any, b: Any): boolean {
  const x = seen(a);
  const y = seen(b);
  return x[0] === y[0] && x[1] === y[1] && x[2] === y[2];
}

/**
 * A cell's formula, its value (the stored result of a formula), and how text in
 * it is read: a bare "007" is a number, a date format makes "2026-05-01" a day.
 */
function seen(cell: Any): [string | null, Any, string] {
  const text = formulaOf(cell);
  const formula = text === null ? null : text.replace(/^=+/, "");
  if (!isArr(cell)) {
    return formula !== null ? [formula, null, ""] : [null, cell ?? null, typeof cell === "string" ? "bare" : ""];
  }
  const value = formula === null ? get(cell, "value") : result(cell);
  const format = typeof value === "string" ? get(get(cell, "format"), "displayFormat") : null;
  return [formula, value, format === "date" || format === "datetime" ? "date" : ""];
}

/** A cell's formula text. A bare "=..." is a formula; in an object cell only `formula` is. */
function formulaOf(cell: Any): string | null {
  const text = isArr(cell) ? get(cell, "formula") : cell;
  return typeof text === "string" && (isArr(cell) || (text.length > 1 && text.startsWith("="))) ? text : null;
}

/** What the writer stores as a formula's result: `computedValue`, or else `value`. */
function result(cell: Any): Any {
  return typeof get(cell, "formula") === "string" ? (get(cell, "computedValue") ?? get(cell, "value")) : null;
}

/** A formula cell without its stored result. */
export function without(cell: Obj): Obj {
  const out: Obj = { ...cell };
  delete out.computedValue;
  if (get(out, "value") !== null) out.value = null;
  return out;
}

function withoutResults(sheets: Any[], formulas: [number, Formula][]): Any[] {
  const out = sheets.slice();
  const copied = new Set<unknown>();
  const writable = (holder: Any, key: string | number): Any => {
    if (!copied.has(holder[key])) {
      holder[key] = Array.isArray(holder[key]) ? holder[key].slice() : { ...holder[key] };
      copied.add(holder[key]);
    }
    return holder[key];
  };
  for (const [i, { key, row, cell }] of formulas) {
    const sheet = writable(out, i);
    const holder = row === null ? writable(sheet, "cells") : writable(writable(sheet, "rows"), row);
    holder[key] = without(cell);
  }
  return out;
}

function eachFormula(sheet: Any, visit: (formula: Formula) => void): void {
  const within = (cells: Any, row: string | null): void => {
    for (const [key, cell] of entriesOf(cells)) {
      const text = formulaOf(cell);
      if (text !== null) visit({ key, row, cell, text });
    }
  };
  within(get(sheet, "cells"), null);
  for (const [r, row] of entriesOf(get(sheet, "rows"))) within(row, r);
}

function onGrid([column, row]: [number, number]): boolean {
  return column < LAST_COLUMN && row >= 1 && row <= LAST_ROW;
}

/**
 * What each defined name means, by its name in lower case. A name that is there
 * twice belongs to one sheet or another, and the list does not say.
 */
function definedNames(schema: Any): Map<string, string | null> {
  const names = new Map<string, string | null>();
  for (const entry of valuesOf(get(schema, "definedNames"))) {
    const name = get(entry, "name");
    if (typeof name !== "string") continue;
    // ASCII only, as the names in a formula are read.
    const key = name.replace(/[A-Z]+/g, (s) => s.toLowerCase());
    const ref = get(entry, "ref");
    names.set(key, typeof ref === "string" && !names.has(key) ? ref : null);
  }
  return names;
}
