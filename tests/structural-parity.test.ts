import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Agent } from '../src/agent';
import { CellAddress } from '../src/workbook/cell-address';

const fixture = JSON.parse(readFileSync(new URL('./fixtures/structural-parity.json', import.meta.url), 'utf8'));

describe('shared structural parity', () => {
  for (const c of fixture.positions) it(c.id, () => {
    const input = structuredClone(fixture.schema);
    const out = Agent.reduce(input, c.op) as any;
    const sheet = out.sheets[0];
    for (const field of ['hiddenRows', 'hiddenColumns', 'rowHeights', 'columnWidths']) expect(sheet[field]).toEqual(c.expected[field]);
    expect(sheet.charts[0].position).toEqual(c.expected.chart);
    expect(sheet.mergedRegions[0]).toEqual(c.expected.merge);
    expect(sheet.dataValidations.map((v: any) => v.range)).toEqual(c.expected.validationRanges);
    for (const field of ['categories', 'series']) expect(sheet.charts[0][field]).toEqual(input.sheets[0].charts[0][field]);
    for (const field of ['tables', 'conditionalFormats', 'autoFilter', 'printArea', 'frozenRows', 'frozenCols']) expect(sheet[field]).toEqual(input.sheets[0][field]);
    expect(out.definedNames).toEqual(input.definedNames);
    expect(out.sheets[1].charts).toEqual(input.sheets[1].charts);
    expect(out.sheets[1].dataValidations).toEqual(input.sheets[1].dataValidations);
    expect(out.sheets[1].cells.A1.formula).toBe('Data!B3');
    expect(Agent.reduce(input, Agent.diff(input, out))).toEqual(out);
    expect(input).toEqual(fixture.schema);
  });
  for (const key of fixture.numericKeys) it(`ignores numeric key ${key}`, () => {
    const read = Agent.read(Agent.toBytes({ sheets: [{ name: 'Data', cells: { [key]: 'ignored', A1: 4 } }] })) as any;
    expect(Object.keys(read.sheets[0].cells)).toEqual(['A1']);
    expect(read.sheets[0].cells.A1.value).toBe(4);
  });
  for (const c of fixture.addresses) it(`bounds ${c.value}`, () => expect(CellAddress.parse(c.value)).toEqual(c.expected));
  for (const c of fixture.lint) it(c.id, () => {
    expect(Agent.lint({ sheets: [{ name: c.name, cells: { A1: 2 } },
      { name: 'Calc', cells: { A1: { formula: c.formula } } }] })).toEqual([]);
  });
  for (const c of fixture.edges) it(c.id, () => {
    const out = Agent.reduce(c.schema, c.op);
    expect(out).toEqual(c.expected);
    expect(Agent.reduce(c.schema, Agent.diff(c.schema, out))).toEqual(out);
  });
  it('replays mixed structural and cell edits exactly', () => {
    let seed = fixture.property.seed;
    for (let i = 0; i < fixture.property.edits; i++) {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      const op = { ...fixture.positions[i % 4].op, at: 2 + seed % 6, count: 1 + seed % 3 };
      const out = Agent.reduce(fixture.schema, [op, { type: 'set_cell', sheet: 'Data', address: 'A1', value: 1000 + i }]);
      expect(Agent.reduce(fixture.schema, Agent.diff(fixture.schema, out))).toEqual(out);
    }
  });
  for (const c of fixture.invalidLint) it(`refuses ${c.formula}`, () => {
    expect(Agent.lint({ sheets: [{ name: 'Data', cells: { A1: { formula: c.formula } } }] }).map(e => e.error)).toEqual(c.errors);
  });
  it('retains the same-written-workbook exception for an empty hidden row', () => {
    const c = fixture.equivalence;
    const b = Agent.reduce(c.schema, c.op) as any;
    const diff = Agent.diff(c.schema, b);
    expect(b.sheets[0].hiddenRows).toEqual(c.expectedHiddenRows);
    expect(diff).toEqual(c.expectedDiff);
    expect((Agent.reduce(Agent.reduce(c.schema, diff), c.reveal) as any).sheets[0].hiddenRows).toEqual([3]);
    expect((Agent.reduce(b, c.reveal) as any).sheets[0].hiddenRows).toEqual([4]);
  });
});
