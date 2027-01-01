import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Agent, Normalizer, unzipSync } from '../src';
import { parseWorksheet, el, els, at } from '../src/reader/xml';
import { schemaErrors } from './tool-schema-check';

const fixture = JSON.parse(readFileSync(new URL('./fixtures/hidden-content.json', import.meta.url), 'utf8'));
function view(schema: any): any {
  return { activeSheet: schema.activeSheet ?? null, sheets: schema.sheets.map((s: any) => ({
    name: s.name, state: s.state ?? 'visible', hiddenRows: s.hiddenRows ?? [], hiddenColumns: s.hiddenColumns ?? [],
    columnWidths: s.columnWidths ?? {}, cellAddresses: Object.keys(s.cells ?? {}),
  })) };
}

describe('shared hidden-content round trips', () => {
  it('preserves visibility when the reader attaches a chart', () => {
    const input = structuredClone(fixture.valid[0].schema);
    Object.assign(input.sheets[0], { cells: { A1: 3 }, hiddenRows: [1], hiddenColumns: [0], charts: [
      { type: 'column', categories: 'A1:A1', series: [{ values: 'A1:A1' }], position: { from: 'C1', to: 'F4' } },
    ] });
    const sheet = (Agent.read(Agent.toBytes(input)) as any).sheets[0];
    expect([sheet.state, sheet.hiddenRows, sheet.hiddenColumns, sheet.charts.length]).toEqual(['hidden', [1], [0], 1]);
  });
  for (const c of fixture.activeRead) it(`keeps the reader active sheet visible: ${c.id}`, () => {
    const read = Agent.read(Buffer.from(c.bytes, 'base64')) as any;
    expect(read.activeSheet).toEqual(c.active);
    if (c.writable) {
      expect(Agent.validate(read)).toEqual([]);
      expect((Agent.read(Agent.toBytes(read)) as any).activeSheet).toEqual(c.active);
    } else expect(() => Agent.toBytes(read)).toThrow();
  });
  it('accepts a hidden-content read through the tool schema and detects each missing field', () => {
    const input = structuredClone(fixture.valid[0].schema);
    const read = Agent.read(Agent.toBytes(input));
    const tool = Agent.toolDefinition();
    expect(schemaErrors(read, tool)).toEqual([]);
    for (const field of ['state', 'hiddenRows', 'hiddenColumns']) {
      const broken = structuredClone(tool) as any;
      delete broken.definitions.Sheet.properties[field];
      expect(schemaErrors(read, broken)).not.toEqual([]);
    }
  });
  it('keeps hidden row metadata in the streamed worksheet reader without a height', () => {
    const cells: unknown[] = [];
    const xml = parseWorksheet('<worksheet><sheetData><row r="2" hidden="true"><c r="A2"><v>1</v></c></row></sheetData></worksheet>', c => cells.push(c));
    expect(cells).toHaveLength(1);
    expect(els(el(xml ?? undefined, 'sheetData'), 'row').map(r => [at(r, 'r'), at(r, 'hidden')])).toEqual([['2', 'true']]);
  });
  for (const c of fixture.valid) {
    it(`reads and preserves ${c.id}`, () => {
      const read = Agent.read(Buffer.from(c.xlsx, 'base64'));
      expect(view(read)).toEqual(c.expected);
      expect(view(Agent.read(Agent.toBytes(read)))).toEqual(c.afterWrite);
      expect(Agent.equivalent(c.schema, read)).toBe(true);
      expect(Agent.diff(c.schema, read)).toEqual([]);
    });
    it(`writes reference attributes ${c.id}`, () => {
      const parts = unzipSync(Agent.toBytes(c.schema));
      for (const [name, expected] of Object.entries(c.parts)) expect(new TextDecoder().decode(parts[name])).toBe(expected);
    });
    it(`keeps rows raw ${c.id}`, () => {
      const read = Agent.read(Buffer.from(c.xlsx, 'base64')) as any;
      expect(read.sheets.map((s: any) => Agent.rows(s))).toEqual(c.rows);
    });
  }
  for (const c of fixture.invalid) it(`refuses without revealing ${c.id}`, () => {
    expect(Agent.validate(c.schema)).toEqual(c.errors);
    expect(Agent.validateAndRepair(c.schema)).toEqual(c.repaired);
  });
  for (const c of fixture.normalize) it(`normalizes ${c.id}`, () => {
    const s = new Normalizer().normalize({ sheets: [c.sheet] }).sheets[0] as any;
    expect({ state: s.state, hiddenRows: s.hiddenRows, hiddenColumns: s.hiddenColumns }).toEqual(c.expected);
  });
  it('reads bounded ODS collapse/filter ranges and hidden tables', () => {
    const read = Agent.read(Buffer.from(fixture.ods.bytes, 'base64'));
    expect(view(read)).toEqual(fixture.ods.expected);
    expect(view(Agent.read(Agent.toBytes(read)))).toEqual(fixture.ods.afterWrite);
  });
});
