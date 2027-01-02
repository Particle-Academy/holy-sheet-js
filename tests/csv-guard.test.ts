import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { Csv, type CsvOptions, type ConversionReport } from "../src/exchange/csv";

interface GuardCase {
  name: string;
  options: CsvOptions | null;
  table: Record<string, unknown>;
  expected: { text: string; report: ConversionReport };
}
const cases: GuardCase[] = JSON.parse(readFileSync(new URL("./fixtures/csv/tables.json", import.meta.url), "utf8")).guardCases;

it("runs the complete shared CSV guard inventory", () => {
  expect(cases).toHaveLength(197);
});
it.each(cases)("keeps the contract bytes and report: $name", (row) => {
  expect(Csv.toCsv(row.table, row.options)).toEqual(row.expected);
});
