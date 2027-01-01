import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent, SheetDiff, SheetReducer } from "../src";

/**
 * An op that changes an input takes the stored result of every formula that
 * reads it, and a diff brings the results `b` has. The cases are in
 * tests/fixtures/formula-result-cases.json, one file with one content for the
 * PHP, Node and Python packages. Its expected results are worked out by hand.
 */
type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any
const TEXT = readFileSync(new URL("./fixtures/formula-result-cases.json", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const FIXTURE: { reduce: Any[]; diff: Any[] } = JSON.parse(TEXT);

/** Every formula's stored result, as the writer takes it. */
function results(workbook: Any): Record<string, Any> {
  const out: Record<string, Any> = {};
  for (const sheet of workbook.sheets) {
    const cells: [string, Any][] = Object.entries(sheet.cells ?? {});
    (sheet.rows ?? []).forEach((row: Any[], r: number) => row.forEach((cell, c) => cells.push([`rows.${r}.${c}`, cell])));
    for (const [address, cell] of cells) {
      if (typeof cell === "string" && cell.startsWith("=")) out[`${sheet.name}!${address}`] = null;
      else if (typeof cell?.formula === "string") out[`${sheet.name}!${address}`] = cell.computedValue ?? cell.value ?? null;
    }
  }
  return out;
}

function withResults(workbook: Any, values: Record<string, Any>): Any {
  const out = structuredClone(workbook);
  for (const [name, computedValue] of Object.entries(values)) {
    const [sheet, address] = name.split("!") as [string, string];
    const cells = out.sheets.find((s: Any) => s.name === sheet).cells;
    cells[address] = { value: null, formula: cells[address].formula, computedValue };
  }
  return out;
}

it("runs the fixture the other packages run", () => {
  expect(createHash("sha256").update(TEXT).digest("hex")).toBe("d9a46b9690f89625aee7fe2fc4ad5d91901649097c9c435f0ac94144f05915c4");
});

describe("reduce keeps only results that are still right", () => {
  it.each(FIXTURE.reduce.map((c) => [c.name, c] as const))("%s", (_, c) => {
    const before = structuredClone(c.workbook);
    const after = SheetReducer.applyAll(c.workbook, c.ops);

    expect(results(after)).toEqual(c.results);
    expect(c.workbook).toEqual(before);
    if (c.control) expect(results(before)).toEqual(c.results);
    else expect(results(before)).not.toEqual(c.results);
    expect(SheetDiff.same(SheetReducer.applyAll(before, SheetDiff.diff(before, after)), after)).toBe(true);
  });
});

describe("diff brings the results the reducer would drop", () => {
  it.each(FIXTURE.diff.map((c) => [c.name, c] as const))("%s", (_, c) => {
    const ops = SheetDiff.diff(c.a, c.b);

    expect(ops).toEqual(c.ops);
    expect(SheetDiff.same(SheetReducer.applyAll(c.a, ops), c.b)).toBe(true);
  });
});

it("writes a file without the old number", () => {
  const workbook = {
    sheets: [
      {
        name: "One",
        cells: {
          A1: { value: 1 },
          B1: { value: null, formula: "A1*2", computedValue: 2 },
          C1: { value: null, formula: "C2+7", computedValue: 7 },
        },
      },
    ],
  };
  const after = SheetReducer.apply(workbook, { type: "set_cell", sheet: "One", address: "A1", value: 10 });
  const cells: Any = Agent.read(Agent.toBytes(after)).sheets[0]!.cells;

  expect(cells.B1.formula).toBe("A1*2");
  expect(cells.B1.computedValue ?? null).toBeNull();
  expect(cells.B1.value ?? null).toBeNull();
  expect(cells.C1.computedValue).toBe(7);
});

/** The same numbers in the three packages. */
function randomFrom(state: number): (n: number) => number {
  return (n) => {
    state = Number((BigInt(state) * 1103515245n + 12345n) % 2147483648n);
    return Math.floor(state / 65536) % n;
  };
}

/** Formulas read the rows above them only, so a pass from the top calculates all. */
function generated(below: (n: number) => number): Any {
  const sheets = ["One", "Two"].map((name) => {
    const cells: Any = {};
    for (let row = 1; row <= 10; row++) {
      for (const column of "ABCD") {
        const kind = below(10);
        if (kind < 2) continue;
        cells[`${column}${row}`] = row < 3 || kind < 5 ? { value: below(50) } : formula(below, row);
      }
    }
    return { name, cells };
  });
  return calculated({ sheets });
}

function formula(below: (n: number) => number, row: number): Any {
  const sheet = (): string => ["One", "Two"][below(2)]!;
  const address = (): string => "ABCD"[below(4)]! + (1 + below(row - 1));
  return { value: null, formula: `${sheet()}!${address()}+SUM(${sheet()}!${address()}:${address()})` };
}

function calculated(workbook: Any): Any {
  const values: Record<string, number> = {};
  const computed: Record<string, number> = {};
  for (let row = 1; row <= 10; row++) {
    for (const sheet of workbook.sheets) {
      for (const column of "ABCD") {
        const cell = sheet.cells[`${column}${row}`];
        if (cell === undefined) continue;
        const key = `${sheet.name}!${column}${row}`;
        if (cell.formula === undefined) {
          values[key] = cell.value;
          continue;
        }
        const [, one, two, c1, r1, c2, r2] = /^(\w+!\w+)\+SUM\((\w+)!([A-D])(\d+):([A-D])(\d+)\)$/.exec(cell.formula) as unknown as string[];
        let total = values[one!] ?? 0;
        for (const c of "ABCD") {
          if (c < (c1! < c2! ? c1! : c2!) || c > (c1! > c2! ? c1! : c2!)) continue;
          for (let r = Math.min(+r1!, +r2!); r <= Math.max(+r1!, +r2!); r++) total += values[`${two}!${c}${r}`] ?? 0;
        }
        values[key] = computed[key] = total;
      }
    }
  }
  return withResults(workbook, computed);
}

it("keeps right results and round-trips generated workbooks", () => {
  const below = randomFrom(20261231);
  let kept = 0;
  let dropped = 0;

  for (let n = 0; n < 150; n++) {
    const a = generated(below);
    const ops: Any[] = [];
    for (let left = 1 + below(3); left > 0; left--) {
      const row = 1 + below(10);
      const op: Any = { type: "set_cell", sheet: ["One", "Two"][below(2)], address: "ABCD"[below(4)]! + row };
      const kind = below(4);
      if (kind === 0) op.type = "clear_cell";
      else if (kind === 1 && row > 1) Object.assign(op, formula(below, row));
      else op.value = below(50);
      ops.push(op);
    }

    const after = SheetReducer.applyAll(a, ops);
    const b = calculated(after);
    const right = results(b);
    for (const [name, result] of Object.entries(results(after))) {
      if (result === null) dropped++;
      else {
        kept++;
        expect(result, name).toBe(right[name]);
      }
    }

    expect(SheetDiff.same(SheetReducer.applyAll(a, SheetDiff.diff(a, b)), b)).toBe(true);
  }

  expect(kept).toBeGreaterThan(1000);
  expect(dropped).toBeGreaterThan(300);
}, 60_000);

it("ends on long chains, circles and many overlapping ranges", () => {
  const n = 10_000;
  const cells: Any = { A1: { value: 1 }, D1: { value: 1 } };
  for (let i = 2; i <= n; i++) {
    cells[`A${i}`] = { value: null, formula: `A${i - 1}+1`, computedValue: i };
    cells[`B${i}`] = { value: null, formula: `B${i - 1}`, computedValue: 0 };
    cells[`C${i}`] = { value: null, formula: `SUM(D$1:D${i})`, computedValue: 1 };
  }
  cells.B2 = { value: null, formula: `B${n}+A1`, computedValue: 1 };
  const a = { sheets: [{ name: "One", cells }] };

  const after = SheetReducer.applyAll(
    a,
    ["A1", "D1"].map((address) => ({ type: "set_cell", sheet: "One", address, value: 5 })),
  );
  expect(new Set(Object.values(results(after)))).toEqual(new Set([null]));

  const b = withResults(after, Object.fromEntries(Object.keys(results(after)).map((name) => [name, 7])));
  expect(SheetDiff.diff(a, b)).toHaveLength(3 * (n - 1) + 2);
}, 60_000);
