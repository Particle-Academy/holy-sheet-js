import { type Any, type Obj, entriesOf, get, isArr, phpTrim } from "./php";
import { without } from "./stored-results";

/**
 * Every place in a schema that names a sheet: formulas, chart ranges, the
 * source of a dropdown, defined names and `activeSheet`. A sheet is known by
 * its name alone, so a rename that leaves these behind makes each of them read
 * nothing, and later read whichever sheet gets the old name next. Mirrors PHP
 * `HolySheet\Ops\SheetReferences`.
 *
 * Only these fields change. A text, a title or a comment that mentions the
 * sheet stays as it is, and so does text inside a formula's quotes.
 *
 * Nothing is mutated; what does not change is shared with the input.
 */

/** A name a formula can hold without quotes. ASCII, as the formula linter reads it. */
const PLAIN = /^[A-Za-z_][A-Za-z0-9_.]*$/;

/** A plain name that is also a cell (`Q1`, `R1C1`) or a value, so it needs quotes. */
const AMBIGUOUS = /^(?:[A-Za-z]{1,3}[0-9]+|[Rr][0-9]*(?:[Cc][0-9]*)?|[Cc][0-9]*|[Tt][Rr][Uu][Ee]|[Ff][Aa][Ll][Ss][Ee])$/;

const lower = (name: string): string => name.toLowerCase();

/** What one run of an unquoted sheet name is made of, `One:Three` included. */
function isNameCode(c: number): boolean {
  return c > 127 || isAlnum(c) || c === 0x5f || c === 0x2e || c === 0x3a;
}

function isAlnum(c: number): boolean {
  return (c >= 0x30 && c <= 0x39) || (c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a);
}

/**
 * The schema with every reference to the sheet at `at` naming `to` instead, or
 * saying `#REF!` for null. The sheet itself is not renamed or removed here.
 * `schema.sheets` is a list.
 */
export function retarget(schema: Obj, at: number, to: string | null): Obj {
  const sheets: Any[] = schema.sheets;
  const exact = get(sheets[at], "name");
  if (typeof exact !== "string" || exact === "" || to === "" || to === exact) return schema;

  const refs = new References(lower(exact), to);

  // Of two sheets with one name, a formula reads the first.
  for (let i = 0; i < at; i++) {
    const name = get(sheets[i], "name");
    if (typeof name === "string" && refs.names(name)) return schema;
  }

  const out: Obj = { ...schema, sheets: sheets.map((s) => (isArr(s) ? refs.sheet(s) : s)) };

  const definedNames = get(schema, "definedNames");
  if (isArr(definedNames)) {
    out.definedNames = mapped(definedNames, (name) => {
      const ref = get(name, "ref");
      return typeof ref === "string" ? changed(name, "ref", refs.formula(ref)) : name;
    });
  }

  const active = get(schema, "activeSheet");
  if ((isArr(active) ? get(active, "name") : active) === exact) {
    if (to === null) delete out.activeSheet;
    else out.activeSheet = isArr(active) ? { ...active, name: to } : to;
  }

  return out;
}

/** An array or an object with every item replaced; itself when none changed. */
function mapped(value: Obj, change: (item: Any) => Any): Any {
  const entries = entriesOf(value).map(([key, item]) => [key, change(item), item] as const);
  if (entries.every(([, next, item]) => next === item)) return value;
  return Array.isArray(value) ? entries.map(([, next]) => next) : Object.fromEntries(entries.map(([key, next]) => [key, next]));
}

function changed(holder: Obj, key: string, value: Any): Obj {
  return holder[key] === value ? holder : { ...holder, [key]: value };
}

class References {
  constructor(
    private readonly from: string,
    private readonly to: string | null,
  ) {}

  names(name: string): boolean {
    return lower(name) === this.from;
  }

  sheet(sheet: Obj): Obj {
    const cell = (c: Any): Any => this.cell(c);
    let out = this.within(sheet, "cells", cell);
    out = this.within(out, "rows", (row) => (isArr(row) ? mapped(row, cell) : row));
    out = this.within(out, "columns", (column) => {
      const validation = get(column, "validation");
      return isArr(validation) ? changed(column, "validation", this.rangeAt(validation, "source")) : column;
    });
    out = this.within(out, "dataValidations", (rule) => this.rangeAt(rule, "source"));
    return this.within(out, "charts", (chart) =>
      isArr(chart) ? this.within(this.rangeAt(chart, "categories"), "series", (series) => this.rangeAt(series, "values")) : chart,
    );
  }

  private within(holder: Obj, key: string, change: (item: Any) => Any): Obj {
    const value = get(holder, key);
    return isArr(value) ? changed(holder, key, mapped(value, change)) : holder;
  }

  /** A cell as `cells` and `rows` hold one: a bare "=..." is a formula, `{"value": "=..."}` is text. */
  private cell(cell: Any): Any {
    if (typeof cell === "string") return cell.startsWith("=") ? this.formula(cell) : cell;
    const before = get(cell, "formula");
    if (typeof before !== "string") return cell;
    const formula = this.formula(before);
    if (formula === before) return cell;
    // A rename leaves the result as it was. Without the sheet there is none.
    return { ...(this.to === null ? without(cell) : cell), formula };
  }

  private rangeAt(holder: Any, key: string): Any {
    const range = get(holder, key);
    return typeof range === "string" ? changed(holder, key, this.range(range)) : holder;
  }

  /** One range, read as `ChartRange` does: the sheet is all before the last "!". */
  private range(text: string): string {
    const bang = text.lastIndexOf("!");
    if (bang < 0) return text;
    let name = phpTrim(text.slice(0, bang));
    const quoted = name.length >= 2 && name.startsWith("'") && name.endsWith("'");
    if (quoted) name = name.slice(1, -1).replace(/''/g, "'");
    return this.names(name) ? this.prefix(this.to, quoted) + text.slice(bang + 1) : text;
  }

  /**
   * One formula, in a single pass. A quote that never closes ends the pass:
   * what follows it is not a formula.
   */
  formula(text: string): string {
    if (!text.includes("!")) return text;

    let out = "";
    let done = 0;
    let i = 0;

    while (i < text.length) {
      const char = text[i]!;

      if (char === '"') {
        // A doubled quote inside the text closes it and opens it again.
        const end = text.indexOf('"', i + 1);
        if (end < 0) break;
        i = end + 1;
        continue;
      }

      if (char === "#" && text.slice(i, i + 5).toUpperCase() === "#REF!") {
        i = afterAddress(text, i + 5);
        continue;
      }

      const start = i;
      const quoted = char === "'";
      let name: string;
      if (quoted) {
        const end = closingQuote(text, i + 1);
        if (end === null) break;
        i = end;
        name = text.slice(start + 1, i - 1).replace(/''/g, "'");
      } else if (isNameCode(text.charCodeAt(i))) {
        while (i < text.length && isNameCode(text.charCodeAt(i))) i++;
        name = text.slice(start, i);
      } else {
        i++;
        continue;
      }

      if (text[i] !== "!") continue;
      i++;

      // `[Book.xlsx]Two!A1` is a sheet of another file.
      if (text[start - 1] !== "]") {
        const prefix = this.replacement(name, quoted);
        if (prefix !== null) {
          out += text.slice(done, start) + prefix;
          done = i;
        }
      }
      i = afterAddress(text, i);
    }

    return done === 0 ? text : out + text.slice(done);
  }

  /** What stands in place of one sheet name and its "!"; null when it names another sheet. */
  private replacement(name: string, quoted: boolean): string | null {
    if (this.names(name)) return this.prefix(this.to, quoted);
    // `One:Three!A1`, the same cell on several sheets.
    const ends = name.split(":");
    if (ends.length !== 2 || !ends.some((end) => this.names(end))) return null;
    const to = this.to;
    return this.prefix(to === null ? null : ends.map((end) => (this.names(end) ? to : end)).join(":"), quoted);
  }

  private prefix(name: string | null, quoted: boolean): string {
    if (name === null) return "#REF!";
    const quote = quoted || name.split(":").some((part) => !PLAIN.test(part) || AMBIGUOUS.test(part));
    return quote ? `'${name.replace(/'/g, "''")}'!` : `${name}!`;
  }
}

/** The position after an address and the ":" of a range, so `Two!A1:Two!B2` names Two twice. */
function afterAddress(text: string, i: number): number {
  while (i < text.length && (isAlnum(text.charCodeAt(i)) || text[i] === "$")) i++;
  return text[i] === ":" ? i + 1 : i;
}

/** The position after the quote that closes a sheet name; '' inside the name is one quote. */
function closingQuote(text: string, i: number): number | null {
  while ((i = text.indexOf("'", i)) >= 0) {
    if (text[i + 1] !== "'") return i + 1;
    i += 2;
  }
  return null;
}
