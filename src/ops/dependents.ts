import { type Inputs, LAST_COLUMN, LOST_SHEET, PLACE, UNKNOWN, formulaInputs } from "./formula-inputs";

/** In a sheet, but at an address that is not known (a cell of `rows`). */
export const SOMEWHERE = -1;
/** In a sheet, where no reference reaches. */
export const OFF_GRID = 0;
/** In no sheet: a range or a defined name. */
const NOWHERE = -1;

/** A cell's position as one number: column and row from 1. */
export function position(column: number, row: number): number {
  return row * LAST_COLUMN + column - 1;
}

/** Ranges by first row, and over them a binary tree of the furthest last row. */
interface Tree {
  leaves: number;
  /** The tree from index 1; 0 is a range that was taken. */
  last: Int32Array;
  first: number[];
  ranges: number[];
}

/**
 * Which formulas read a changed cell, directly or through other formulas.
 * Mirrors PHP `HolySheet\Ops\Dependents`.
 *
 * A formula is a node. So are a range that formulas name and a defined name, one
 * node each however many formulas use it. Following the changes visits a node
 * once, so a circle of references ends, and it is a loop, so a long chain does
 * not nest.
 *
 * A range is found from a cell in it without reading its cells: it is filed
 * under the few power-of-two blocks of columns that cover it, and each block
 * keeps its ranges by first row, with the furthest last row on top. A range that
 * was found is taken out. The work grows with formulas, ranges and changed
 * cells, never with one times another.
 */
export class Dependents {
  /** By node: its sheet, its position, and the flags of its `Inputs`. */
  private readonly sheetOf: number[] = [];
  private readonly positionOf: number[] = [];
  private readonly flagsOf: number[] = [];

  /** First edge by sheet and position, by sheet for anything in it, and by range or defined name. */
  private readonly ofCell = new Map<number, Map<number, number>>();
  private readonly ofSheet = new Map<number, number>();
  private readonly ofNode = new Map<number, number>();

  /** The node that last got an edge from the sheet. */
  private readonly lastOfSheet = new Map<number, number>();

  /** Edges, as linked lists: the node that reads, and the next edge. 0 ends a list. */
  private readonly reader: number[] = [0];
  private readonly next: number[] = [0];

  /** Defined name to its node, null for one that cannot be told. */
  private readonly names = new Map<string, number | null>();
  /** A range to its node, and that to its rows. */
  private readonly ranges = new Map<string, number>();
  private readonly rowsOf = new Map<number, [number, number]>();
  /** Range nodes by sheet and block of columns. */
  private readonly blocks = new Map<number, Map<number, number[]>>();

  /**
   * @param sheets sheet name, in lower case, to its number
   * @param definedNames name, in lower case, to what it means; null when that cannot be told
   * @param room edges to keep at most. A formula past it counts as one that cannot be told.
   */
  constructor(
    private readonly sheets: Map<string, number>,
    private sheetCount: number,
    private readonly definedNames: Map<string, string | null>,
    private room: number,
  ) {}

  /** Adds a formula; returns its node. */
  add(sheet: number, at: number, formula: string): number {
    const node = this.node(sheet, at);
    this.flagsOf[node] = this.room > 0 ? this.link(node, sheet, formulaInputs(formula)) : UNKNOWN;
    return node;
  }

  /** Adds something at an address that is not known, which reads the whole sheet. */
  addWholeSheet(sheet: number): void {
    this.edge(this.ofSheet, sheet, this.node(sheet, SOMEWHERE));
  }

  flags(node: number): number {
    return this.flagsOf[node]!;
  }

  private node(sheet: number, at: number): number {
    this.sheetOf.push(sheet);
    this.positionOf.push(at);
    return this.flagsOf.push(0) - 1;
  }

  private edge(firsts: Map<number, number>, key: number, reader: number): void {
    this.next.push(firsts.get(key) ?? 0);
    firsts.set(key, this.reader.push(reader) - 1);
    this.room--;
  }

  private link(node: number, own: number, inputs: Inputs): number {
    for (const name of inputs.names) {
      const named = this.name(name);
      if (named === null) return inputs.flags | UNKNOWN;
      this.edge(this.ofNode, named, node);
    }

    for (const [name, c1, r1, c2, r2] of inputs.ranges) {
      let sheet = own;
      if (name !== null) {
        let number = this.sheets.get(name);
        if (number === undefined) this.sheets.set(name, (number = this.sheetCount++));
        sheet = number;
      }

      if (c1 === c2 && r1 === r2) {
        this.edge(inner(this.ofCell, sheet), position(c1, r1), node);
        this.readsSheet(sheet, node);
        continue;
      }

      const key = `${sheet}:${c1}:${r1}:${c2}:${r2}`;
      let range = this.ranges.get(key);
      if (range === undefined) {
        range = this.node(NOWHERE, 0);
        this.ranges.set(key, range);
        this.rowsOf.set(range, [r1, r2]);
        this.readsSheet(sheet, range);
        let low = c1 - 1 + LAST_COLUMN;
        let high = c2 + LAST_COLUMN;
        for (; low < high; low >>= 1, high >>= 1) {
          if (low & 1) this.file(sheet, low++, range);
          if (high & 1) this.file(sheet, --high, range);
        }
      }
      this.edge(this.ofNode, range, node);
    }

    return inputs.flags;
  }

  private file(sheet: number, block: number, range: number): void {
    const blocks = inner(this.blocks, sheet);
    const ranges = blocks.get(block);
    if (ranges === undefined) blocks.set(block, [range]);
    else ranges.push(range);
    this.room--;
  }

  private readsSheet(sheet: number, node: number): void {
    if (this.lastOfSheet.get(sheet) !== node) {
      this.lastOfSheet.set(sheet, node);
      this.edge(this.ofSheet, sheet, node);
    }
  }

  private name(name: string): number | null {
    const known = this.names.get(name);
    if (known !== undefined) return known;

    const means = this.definedNames.get(name) ?? null;
    const inputs = means === null ? null : formulaInputs(means);
    let node: number | null = null;
    // A name on a sheet that was removed had a meaning before the ops.
    if (
      inputs !== null &&
      inputs.names.length === 0 &&
      (inputs.flags & ~PLACE) === 0 &&
      !inputs.ranges.some(([sheet]) => sheet === LOST_SHEET)
    ) {
      node = this.node(NOWHERE, 0);
      this.link(node, NOWHERE, inputs);
    }
    this.names.set(name, node);
    return node;
  }

  /**
   * Every node that reads what changed.
   *
   * @param flags nodes with any of these changed by themselves
   * @param changed nodes that changed by themselves
   * @param sheets sheets where anything may have changed
   * @param cells changed positions by sheet
   */
  of(flags: number, changed: Iterable<number>, sheets: Iterable<number>, cells: Map<number, number[]>): Uint8Array {
    const found = new Uint8Array(this.sheetOf.length);
    const todo: number[] = [];
    const trees = new Map<number, Map<number, Tree>>();
    const done = new Set<number>();

    const markNode = (node: number): void => {
      if (found[node] === 0) {
        found[node] = 1;
        todo.push(node);
      }
    };
    const mark = (edge: number): void => {
      for (; edge !== 0; edge = this.next[edge]!) markNode(this.reader[edge]!);
    };
    const sheetChanged = (sheet: number): void => {
      if (!done.has(sheet)) {
        done.add(sheet);
        mark(this.ofSheet.get(sheet) ?? 0);
      }
    };
    const cellChanged = (sheet: number, at: number): void => {
      if (at === OFF_GRID || done.has(sheet)) return;
      mark(this.ofCell.get(sheet)?.get(at) ?? 0);
      const blocks = this.blocks.get(sheet);
      if (blocks === undefined) return;
      const row = Math.floor(at / LAST_COLUMN);
      for (let block = (at % LAST_COLUMN) + LAST_COLUMN; block > 0; block >>= 1) {
        const ranges = blocks.get(block);
        if (ranges === undefined) continue;
        const grown = inner(trees, sheet);
        let tree = grown.get(block);
        if (tree === undefined) grown.set(block, (tree = this.tree(ranges)));
        take(tree, row, markNode);
      }
    };

    for (const node of changed) markNode(node);
    if (flags !== 0) {
      this.flagsOf.forEach((has, node) => {
        if (has & flags) markNode(node);
      });
    }
    for (const sheet of sheets) sheetChanged(sheet);
    for (const [sheet, positions] of cells) {
      for (const at of positions) cellChanged(sheet, at);
    }

    for (let node = todo.pop(); node !== undefined; node = todo.pop()) {
      const sheet = this.sheetOf[node]!;
      if (sheet === NOWHERE) mark(this.ofNode.get(node) ?? 0);
      else if (this.positionOf[node] === SOMEWHERE) sheetChanged(sheet);
      else cellChanged(sheet, this.positionOf[node]!);
    }

    return found;
  }

  private tree(ranges: number[]): Tree {
    const rows = (range: number): [number, number] => this.rowsOf.get(range)!;
    ranges = ranges.slice().sort((a, b) => rows(a)[0] - rows(b)[0]);
    let leaves = 1;
    while (leaves < ranges.length) leaves *= 2;
    const last = new Int32Array(2 * leaves);
    ranges.forEach((range, i) => (last[leaves + i] = rows(range)[1]));
    for (let i = leaves - 1; i > 0; i--) last[i] = Math.max(last[2 * i]!, last[2 * i + 1]!);
    return { leaves, last, first: ranges.map((range) => rows(range)[0]), ranges };
  }
}

/** Takes every range with `row` in it out of the tree. */
function take({ leaves, last, first, ranges }: Tree, row: number, found: (range: number) => void): void {
  while (last[1]! >= row) {
    // The first range that ends at or after the row.
    let i = 1;
    while (i < leaves) {
      i *= 2;
      if (last[i]! < row) i++;
    }
    // It starts after the row, and so does every one behind it.
    if (first[i - leaves]! > row) break;
    found(ranges[i - leaves]!);
    last[i] = 0;
    for (i >>= 1; i > 0; i >>= 1) last[i] = Math.max(last[2 * i]!, last[2 * i + 1]!);
  }
}

function inner<V>(outer: Map<number, Map<number, V>>, key: number): Map<number, V> {
  let map = outer.get(key);
  if (map === undefined) outer.set(key, (map = new Map()));
  return map;
}
