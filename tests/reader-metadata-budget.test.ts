import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { Agent, ReadLimitExceeded, unzipSync, zipSync } from '../src';
import { ReadLimits } from '../src/reader/read-limits';

const fixture = JSON.parse(readFileSync(new URL('./fixtures/hidden-content.json', import.meta.url), 'utf8'));
function refusal(bytes: Uint8Array, maximum: number): void {
  let caught: unknown;
  try { Agent.read(bytes, { limits: { maxRepeatedCells: maximum } }); } catch (error) { caught = error; }
  expect(caught).toBeInstanceOf(ReadLimitExceeded);
  expect(caught).toMatchObject({ limit: 'maxRepeatedCells', max: maximum });
}
function workbook(): Uint8Array {
  return Agent.toBytes({ sheets: ['One', 'Two', 'Three'].map(name => ({ name, cells: { B1: 1 }, hiddenColumns: [0] })) });
}
it.each(['xlsx', 'ods'])('uses the workbook metadata budget: %s', format => {
  refusal(Buffer.from(format === 'xlsx' ? fixture.valid[0].xlsx : fixture.ods.bytes, 'base64'), 1);
});
it('keeps the ordinary ODS fixture readable at its exact metadata budget', () => {
  const bytes = Buffer.from(fixture.ods.bytes, 'base64');
  expect(Agent.read(bytes, { limits: { maxRepeatedCells: 4 } })).toEqual(Agent.read(bytes));
});
it('shares the budget across sheets without changing sheet selection', () => {
  const bytes = workbook();
  refusal(bytes, 2);
  expect((Agent.read(bytes, { sheet: 'Two', limits: { maxRepeatedCells: 1 } }) as any).sheets[0].hiddenColumns).toEqual([0]);
});
it('counts a worksheet again when another sheet uses its part', () => {
  const parts = unzipSync(workbook());
  const name = 'xl/_rels/workbook.xml.rels';
  parts[name] = new TextEncoder().encode(new TextDecoder().decode(parts[name]).replace(/worksheets\/sheet[23]\.xml/g, 'worksheets/sheet1.xml'));
  refusal(zipSync(Object.entries(parts).map(([name, data]) => ({ name, data }))), 4);
});
it('includes materialized column widths in the workbook budget', () => {
  const bytes = Agent.toBytes({ sheets: [{ name: 'One', cells: { C1: 1 }, columnWidths: [100, 110, 120] }] });
  refusal(bytes, 2);
  expect((Agent.read(bytes, { limits: { maxRepeatedCells: 3 } }) as any).sheets[0].columnWidths).toEqual({ 0: 100, 1: 110, 2: 120 });
});
it('counts row metadata before adding each new index', () => {
  const bytes = Agent.toBytes({ sheets: [{ name: 'One', cells: { A3: 1 }, hiddenRows: [1, 2, 3] }] });
  refusal(bytes, 2);
  expect((Agent.read(bytes, { limits: { maxRepeatedCells: 3 } }) as any).sheets[0].hiddenRows).toEqual([1, 2, 3]);
});
it('charges overlapping ranges once and shares later charges', () => {
  const limits = ReadLimits.from({ maxRepeatedCells: 4 });
  limits.expandedIndexes([[1, 3], [2, 4], [8, 7]]);
  expect(() => limits.expandedIndexes([[1, 1]])).toThrow(ReadLimitExceeded);
});
