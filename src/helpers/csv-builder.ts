import { isNumericString } from "../util";
import type { BuilderOptions, ColumnSchema, HolySheetSchema } from "../schema/types";
import { ArrayBuilder } from "./array-builder";

/**
 * CSV string → Holy Sheet schema. Mirrors PHP `Helpers\CsvBuilder`, but takes
 * CSV *content* (isomorphic). To convert a file in Node, read it yourself and
 * pass the string. First row is treated as headers.
 *
 * A field is a number only when that number is written the same way. Anything
 * else is text, and text a writer would turn into a number or a formula ("007",
 * "=A1") is an object cell, `{ value: "007" }`, which it leaves alone.
 */
export const CsvBuilder = {
  build(csv: string, options: BuilderOptions = {}): HolySheetSchema {
    const delimiter = options.delimiter ?? ",";
    const enclosure = options.enclosure ?? '"';
    const sheetName = options.sheetName ?? "Sheet 1";

    // A byte order mark is no part of the first header.
    const rows = parseRows(csv.charCodeAt(0) === 0xfeff ? csv.slice(1) : csv, delimiter, enclosure);

    if (rows.length === 0) {
      return { sheets: [{ name: sheetName, columns: [], rows: [] }] };
    }

    const headers = rows[0]!.map((v) => String(v));
    // The decimal places each number was written with: "3.00" is 3 with two.
    // By column, as [row, places], and only where there are any.
    const places = new Map<number, Array<[row: number, places: number]>>();
    const dataRows = rows.slice(1).map((row, r) =>
      row.map((cell, c) => {
        const number = numberOf(cell);
        if (number !== null) {
          if (number.places > 0) {
            const column = places.get(c);
            if (column === undefined) places.set(c, [[r, number.places]]);
            else column.push([r, number.places]);
          }
          return number.value;
        }
        return isNumericString(cell) || cell.startsWith("=") ? { value: cell } : cell;
      }),
    );

    const schema = ArrayBuilder.build(dataRows, headers, sheetName, options);
    const sheet = schema.sheets[0]!;
    for (const [c, column] of ((sheet.columns ?? []) as ColumnSchema[]).entries()) {
      const written = places.get(c);
      if (written === undefined) continue;
      const most = written.reduce((max, [, n]) => Math.max(max, n), 0);
      if (column.type === "integer" || column.type === "number" || column.type === "currency") {
        if (most > (column.decimals ?? 0)) {
          if (column.type === "integer") column.type = "number";
          column.decimals = Math.min(10, most);
        }
      } else if (column.type === "auto") {
        for (const [r, n] of written) {
          const row = dataRows[r] as unknown[];
          row[c] = { value: row[c], format: { decimals: Math.min(10, n) } };
        }
      }
    }
    return schema;
  },
};

/**
 * The number a field is and the decimal places it is written with, or null when
 * writing that number would not give the field back: "007", "+5", "1e5", " 12",
 * more than the 15 digits or 14 decimal places a file holds.
 */
function numberOf(field: string): { value: number; places: number } | null {
  const m = /^-?(0|[1-9][0-9]*)(?:\.([0-9]+))?$/.exec(field);
  if (m === null) return null;
  const whole = m[1]!;
  const places = m[2] ?? "";
  let end = places.length;
  while (end > 0 && places[end - 1] === "0") end--;
  const all = whole + places.slice(0, end);
  let start = 0;
  while (all[start] === "0") start++;
  const digits = all.length - start;
  if (digits === 0 && field.startsWith("-")) return null; // -0
  if (digits > 15 || whole.length > 15 || end > 14) return null;
  if (places.length > 10 && end < places.length) return null; // zeros no format can show
  return { value: Number(field), places: places.length };
}

/** RFC-4180-ish CSV parser: quoted fields, doubled quotes, embedded newlines. */
function parseRows(csv: string, delimiter: string, quote: string): string[][] {
  const rows: string[][] = [];
  let field = "";
  let row: string[] = [];
  let inQuotes = false;
  let started = false; // did this row have any content/field?
  // A quote opens a quoted field only at its start: in `5" pipe` it is a character.
  let opened = false;

  const pushField = (): void => {
    row.push(field);
    field = "";
    opened = false;
    started = true;
  };
  const pushRow = (): void => {
    pushField();
    rows.push(row);
    row = [];
    started = false;
  };

  for (let i = 0; i < csv.length; i++) {
    const ch = csv[i]!;
    if (inQuotes) {
      if (ch === quote) {
        if (csv[i + 1] === quote) {
          field += quote;
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }
    if (ch === quote && field === "" && !opened) {
      inQuotes = true;
      opened = true;
      started = true;
      continue;
    }
    if (ch === delimiter) {
      pushField();
      continue;
    }
    if (ch === "\r") {
      if (csv[i + 1] === "\n") i++;
      pushRow();
      continue;
    }
    if (ch === "\n") {
      pushRow();
      continue;
    }
    field += ch;
    started = true;
  }
  // trailing field/row (skip a purely-empty trailing line)
  if (field !== "" || row.length > 0 || started) pushRow();

  // Drop blank lines (a single empty field), matching fgetcsv's blank-line skip.
  return rows.filter((r) => !(r.length === 1 && r[0] === ""));
}
