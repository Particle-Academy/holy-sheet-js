import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { Agent, ReadLimitExceeded, unzipSync, zipSync } from '../src';
import { ReadLimits } from '../src/reader/read-limits';

const fixture = JSON.parse(readFileSync(new URL('./fixtures/hidden-content.json', import.meta.url), 'utf8'));
function refusal(bytes: Uint8Array, maximum: number, limit = 'maxRepeatedCells'): void {
  let caught: unknown;
  try { Agent.read(bytes, { limits: { [limit]: maximum } }); } catch (error) { caught = error; }
  expect(caught).toBeInstanceOf(ReadLimitExceeded);
  expect(caught).toMatchObject({ limit, max: maximum });
}
function workbook(): Uint8Array {
  return Agent.toBytes({ sheets: ['One', 'Two', 'Three'].map(name => ({ name, cells: { B1: 1 }, hiddenColumns: [0] })) });
}
it.each(['xlsx', 'ods'])('uses the workbook metadata budget: %s', format => {
  const bytes = format === 'xlsx' ? Buffer.from(fixture.valid[0].xlsx, 'base64') : readFileSync(new URL('./fixtures/repeated-metadata.ods', import.meta.url));
  refusal(bytes, 1, format === 'xlsx' ? 'maxCells' : 'maxRepeatedCells');
});
it('keeps the ordinary ODS fixture readable at its exact metadata budget', () => {
  const bytes = Buffer.from(fixture.ods.bytes, 'base64');
  expect(Agent.read(bytes, { limits: { maxRepeatedCells: 1 } })).toEqual(Agent.read(bytes));
});
it('shares the budget across sheets without changing sheet selection', () => {
  const bytes = workbook();
  refusal(bytes, 3, 'maxCells');
  expect((Agent.read(bytes, { sheet: 'Two', limits: { maxRepeatedCells: 1 } }) as any).sheets[0].hiddenColumns).toEqual([0]);
});
it('counts a worksheet again when another sheet uses its part', () => {
  const parts = unzipSync(workbook());
  const name = 'xl/_rels/workbook.xml.rels';
  parts[name] = new TextEncoder().encode(new TextDecoder().decode(parts[name]).replace(/worksheets\/sheet[23]\.xml/g, 'worksheets/sheet1.xml'));
  refusal(zipSync(Object.entries(parts).map(([name, data]) => ({ name, data }))), 5, 'maxCells');
});
it('includes materialized column widths in the workbook budget', () => {
  const bytes = Agent.toBytes({ sheets: [{ name: 'One', cells: { C1: 1 }, columnWidths: [100, 110, 120] }] });
  refusal(bytes, 3, 'maxCells');
  expect((Agent.read(bytes, { limits: { maxCells: 4, maxRepeatedCells: 1 } }) as any).sheets[0].columnWidths).toEqual({ 0: 100, 1: 110, 2: 120 });
});
it('does not charge stored row metadata as repeated cells', () => {
  const parts = unzipSync(Agent.toBytes({ sheets: [{ name: 'One', cells: { A1: 'Value', A2: 1, A3: 2, A4: 3 }, hiddenRows: [2, 3, 4] }] }));
  const name = 'xl/worksheets/sheet1.xml';
  parts[name] = new TextEncoder().encode(new TextDecoder().decode(parts[name]).replace('</worksheet>', '<autoFilter ref="A1:A4"/></worksheet>'));
  const bytes = zipSync(Object.entries(parts).map(([name, data]) => ({ name, data })));
  expect((Agent.read(bytes, { limits: { maxRepeatedCells: 1 } }) as any).sheets[0].hiddenRows).toEqual([2, 3, 4]);
});
it('charges overlapping ranges once and shares later charges', () => {
  const limits = ReadLimits.from({ maxCells: 4 });
  limits.expandedIndexes([[1, 3], [2, 4], [8, 7]]);
  expect(() => limits.expandedIndexes([[1, 1]])).toThrow(ReadLimitExceeded);
});
it('charges only additional ODS index copies and retains their workbook total', () => {
  const limits = ReadLimits.from({ maxRepeatedCells: 1 });
  limits.repeatedIndexes([[2, 2], [3, 4]]);
  expect(() => limits.repeatedIndexes([[1, 2]])).toThrow(ReadLimitExceeded);
});
it('keeps independently stored widths out of the repeat budget', () => {
  const sheets = Array.from({ length: 20 }, (_, i) => ({ name: 'Sheet'+i, cells: { A1: 1 }, columnWidths: [100, 110, 120] }));
  expect(Agent.read(Agent.toBytes({ sheets }), { limits: { maxCells: 80, maxRepeatedCells: 1 } }).sheets).toHaveLength(20);
});
it('keeps stored ODS rows and columns out of the repeat budget', () => {
  const bytes = readFileSync(new URL('./fixtures/stored-metadata.ods', import.meta.url));
  const s = Agent.read(bytes, { limits: { maxRepeatedCells: 1 } }).sheets[0]!;
  expect([s.hiddenRows, s.hiddenColumns]).toEqual([[1, 2, 3], [0, 1, 2]]);
});
it.each(['hiddenRows', 'rowHeights'])('charges copied %s without cells', field => {
  const sheets = ['One', 'Two', 'Three'].map(name => ({ name, cells: {}, mergedRegions: [{ start: 'A1', end: 'A3' }], [field]: field === 'hiddenRows' ? [1, 2, 3] : { 1: 32, 2: 32, 3: 32 } }));
  expect(Agent.read(Agent.toBytes({ sheets }), { limits: { maxRepeatedCells: 1 } }).sheets).toHaveLength(3);
  for (const count of [2, 3]) {
    const parts = unzipSync(Agent.toBytes({ sheets: sheets.slice(0, count) }));
    const name = 'xl/_rels/workbook.xml.rels';
    parts[name] = new TextEncoder().encode(new TextDecoder().decode(parts[name]).replace(/worksheets\/sheet[23]\.xml/g, 'worksheets/sheet1.xml'));
    const bytes = zipSync(Object.entries(parts).map(([name, data]) => ({ name, data })));
    if (count === 2) {
      const read = Agent.read(bytes, { limits: { maxRepeatedCells: 3 } }).sheets;
      expect(read).toHaveLength(2);
      for (const sheet of read) expect(sheet[field]).toEqual(sheets[0]![field]);
    } else refusal(bytes, 3);
  }
});
