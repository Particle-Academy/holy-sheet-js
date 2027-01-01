import { type Token, formulaTokens } from "../schema/formula-linter";

/**
 * What one formula reads: the cells, ranges and names in its text. Nothing is
 * evaluated. Mirrors PHP `HolySheet\Ops\FormulaInputs`.
 *
 * Anything that cannot be told from the text alone is `UNKNOWN`: a function that
 * is not in `FUNCTIONS` (INDIRECT, OFFSET, NOW, RAND, an add-in's), a table or
 * external reference, `One:Three!A1`, a spilled range, a range that ends in a
 * function, and text that is not a formula.
 */

/** What it reads cannot be told. */
export const UNKNOWN = 1;
/** It also reads which rows are hidden. */
export const HIDDEN = 2;
/** It also reads how cells look (CELL). */
export const LOOK = 4;
/** Its result depends on the cell it is in. */
export const PLACE = 8;
/** Not every reference in it is absolute and names its sheet, so as a defined name it means something else in each cell. */
export const RELATIVE = 16;

export const LAST_ROW = 1048576;
export const LAST_COLUMN = 16384;

/** The sheet that `#REF!A1` names, as the tokenizer reads it. */
export const LOST_SHEET = "#ref?";

/** The longest formula a spreadsheet takes. */
const MAX_LENGTH = 8192;

/**
 * The functions whose result is decided by what is between their brackets, each
 * with the arguments that take a range whole, as bits (argument 0 is bit 0, -1
 * is all of them). A range anywhere else gives the formula the one cell of it in
 * line with the formula.
 */
const TABLE: Record<string, number> = {
  SUM: -1, AVERAGE: -1, AVG: -1, AVERAGEA: -1, COUNT: -1, COUNTA: -1, COUNTBLANK: -1,
  MIN: -1, MAX: -1, MINA: -1, MAXA: -1, PRODUCT: -1, MEDIAN: -1, MODE: -1, "MODE.SNGL": -1,
  STDEV: -1, "STDEV.S": -1, "STDEV.P": -1, STDEVP: -1, STDEVA: -1, STDEVPA: -1,
  VAR: -1, "VAR.S": -1, "VAR.P": -1, VARP: -1, VARA: -1, VARPA: -1,
  SUMSQ: -1, SUMPRODUCT: -1, AND: -1, OR: -1, XOR: -1, GEOMEAN: -1, HARMEAN: -1,
  AVEDEV: -1, DEVSQ: -1, GCD: -1, LCM: -1, CONCAT: -1, CORREL: -1, PEARSON: -1,
  SLOPE: -1, INTERCEPT: -1, RSQ: -1, SUMX2MY2: -1, SUMX2PY2: -1, SUMXMY2: -1, ROWS: -1, COLUMNS: -1,
  TEXTJOIN: -4, NPV: -2, SUBTOTAL: -2, AGGREGATE: -4,
  IRR: 1, MIRR: 1, XIRR: 3, XNPV: 6, LARGE: 1, SMALL: 1, TRIMMEAN: 1,
  PERCENTILE: 1, "PERCENTILE.INC": 1, "PERCENTILE.EXC": 1, PERCENTRANK: 1,
  QUARTILE: 1, "QUARTILE.INC": 1, "QUARTILE.EXC": 1, RANK: 2, "RANK.EQ": 2, "RANK.AVG": 2,
  SUMIF: 5, AVERAGEIF: 5, COUNTIF: 1,
  SUMIFS: 0x2AAAAAAB, AVERAGEIFS: 0x2AAAAAAB, MAXIFS: 0x2AAAAAAB, MINIFS: 0x2AAAAAAB, COUNTIFS: 0x15555555,
  VLOOKUP: 2, HLOOKUP: 2, LOOKUP: 6, XLOOKUP: 6, MATCH: 2, XMATCH: 2, INDEX: 1,
  IF: 0, IFERROR: 0, IFNA: 0, IFS: 0, SWITCH: 0, CHOOSE: 0, NOT: 0, TRUE: 0, FALSE: 0, NA: 0,
  ABS: 0, SIGN: 0, SQRT: 0, EXP: 0, LN: 0, LOG: 0, LOG10: 0, POWER: 0, MOD: 0, INT: 0, TRUNC: 0,
  ROUND: 0, ROUNDUP: 0, ROUNDDOWN: 0, MROUND: 0, CEILING: 0, "CEILING.MATH": 0, FLOOR: 0, "FLOOR.MATH": 0,
  EVEN: 0, ODD: 0, FACT: 0, COMBIN: 0, PERMUT: 0, QUOTIENT: 0, PI: 0, DEGREES: 0, RADIANS: 0,
  SIN: 0, COS: 0, TAN: 0, ASIN: 0, ACOS: 0, ATAN: 0, ATAN2: 0, SINH: 0, COSH: 0, TANH: 0,
  LEN: 0, LEFT: 0, RIGHT: 0, MID: 0, UPPER: 0, LOWER: 0, PROPER: 0, TRIM: 0, CLEAN: 0,
  SUBSTITUTE: 0, REPLACE: 0, FIND: 0, SEARCH: 0, REPT: 0, TEXT: 0, VALUE: 0, NUMBERVALUE: 0, EXACT: 0,
  CHAR: 0, CODE: 0, UNICHAR: 0, UNICODE: 0, FIXED: 0, DOLLAR: 0, T: 0, N: 0, CONCATENATE: 0, HYPERLINK: 0,
  DATE: 0, TIME: 0, DATEVALUE: 0, TIMEVALUE: 0, YEAR: 0, MONTH: 0, DAY: 0, HOUR: 0, MINUTE: 0, SECOND: 0,
  WEEKDAY: 0, WEEKNUM: 0, ISOWEEKNUM: 0, EDATE: 0, EOMONTH: 0, DAYS: 0, DAYS360: 0, DATEDIF: 0, YEARFRAC: 0,
  NETWORKDAYS: 4, WORKDAY: 4, "NETWORKDAYS.INTL": 8, "WORKDAY.INTL": 8,
  ISBLANK: 0, ISNUMBER: 0, ISTEXT: 0, ISNONTEXT: 0, ISLOGICAL: 0, ISERROR: 0, ISERR: 0, ISNA: 0,
  ISEVEN: 0, ISODD: 0, "ERROR.TYPE": 0, TYPE: 0, ROW: 0, COLUMN: 0,
  PMT: 0, IPMT: 0, PPMT: 0, PV: 0, FV: 0, RATE: 0, NPER: 0, SLN: 0, SYD: 0, DB: 0, DDB: 0,
  EFFECT: 0, NOMINAL: 0,
};
const FUNCTIONS = new Map(Object.entries(TABLE));

/** A sheet name (lower case; null for the formula's own sheet), then first column, first row, last column, last row, all from 1. */
export type Range = [string | null, number, number, number, number];
export interface Inputs {
  flags: number;
  ranges: Range[];
  /** Names it uses, in lower case. */
  names: string[];
}

/** Columns and rows; null for a name, whose size is not known. */
type Shape = [number, number] | null;
/** Column and row from 1, null for the one that is not there (`A` in A:C, `2` in 2:5), and whether it is absolute. */
type End = [number | null, number | null, boolean];
interface Open {
  name: string | null;
  mask: number;
  arg: number;
  shapes: Map<number, [number, number]>;
}

export function formulaInputs(formula: string): Inputs {
  formula = formula.replace(/^=+/, "");
  // Empty is what a follower of a shared formula reads as.
  const tokens = isBlank(formula) || tooLong(formula) ? null : formulaTokens(quoteNames(formula));
  const reader = new Reader(tokens ?? []);
  const known = tokens !== null && reader.scan();
  const look = readsLooks(formula) ? LOOK : 0;
  return known
    ? { flags: reader.flags | look, ranges: reader.ranges, names: reader.names }
    : { flags: reader.flags | look | UNKNOWN, ranges: [], names: [] };
}

/** Whether it reads how cells look, which CELL does. */
export function readsLooks(formula: string): boolean {
  return /CELL[ ]*[(]/i.test(formula);
}

/** PHP `trim($formula) === ''`. */
function isBlank(formula: string): boolean {
  return /^[ \t\n\r\0\x0b]*$/.test(formula);
}

function tooLong(formula: string): boolean {
  return formula.length > MAX_LENGTH && (formula.length > 2 * MAX_LENGTH || [...formula].length > MAX_LENGTH);
}

/** `Übersicht!A1` as `'Übersicht'!A1`: the tokenizer takes letters outside ASCII in quotes only. */
function quoteNames(formula: string): string {
  if (!/[\u0080-\uffff]/.test(formula)) return formula;
  return formula.replace(/"[^"]*"|'[^']*'|([A-Za-z0-9_.\u0080-\uffff]+)!/g, (text: string, name?: string) =>
    name === undefined ? text : `'${name}'!`,
  );
}

class Reader {
  flags = 0;
  ranges: Range[] = [];
  names: string[] = [];
  private shape: Shape = null;

  constructor(private readonly tokens: Token[]) {}

  /** False when what the formula reads cannot be told. */
  scan(): boolean {
    /** The brackets around this token. */
    const open: Open[] = [];
    let i = 0;

    while (i < this.tokens.length) {
      const { type, value } = this.tokens[i]!;

      if (type === "OP") {
        if (value === ":" || value === "!") return false;
        if (value === "(") {
          open.push({ name: null, mask: 0, arg: 0, shapes: new Map() });
        } else if (value === ",") {
          const top = open[open.length - 1];
          if (top === undefined) return false;
          top.arg++;
        } else if (value === ")") {
          const call = open.pop();
          if (call === undefined) return false;
          // The cells these add up are as many as the cells they test, however
          // many the third argument names.
          if ((call.name === "SUMIF" || call.name === "AVERAGEIF") && call.arg > 1) {
            const tested = call.shapes.get(0);
            const added = call.shapes.get(2);
            if (tested === undefined || added === undefined || tested[0] !== added[0] || tested[1] !== added[1]) return false;
          }
        }
        i++;
        continue;
      }

      if (type === "STRING") {
        i++;
        continue;
      }

      if (type === "IDENT" && this.isOp(i + 1, "(")) {
        const name = value.toUpperCase().replace(/^(?:_XLFN\.)?(?:_XLWS\.)?/, "");
        const mask = FUNCTIONS.get(name);
        if (mask === undefined) return false;
        if (name === "ROW" || name === "COLUMN") this.flags |= PLACE;
        else if (name === "SUBTOTAL" || name === "AGGREGATE") this.flags |= HIDDEN;
        open.push({ name, mask, arg: 0, shapes: new Map() });
        i += 2;
        continue;
      }

      if (type === "NUMBER" && !this.isOp(i + 1, ":")) {
        // 1E-3 is read as 1, E, -, 3.
        const next = this.tokens[i + 1];
        i += next !== undefined && next.type === "IDENT" && /^[Ee][0-9]*$/.test(next.value) ? 2 : 1;
        continue;
      }

      const end = this.operand(i);
      if (end === null) return false;
      const shape = this.shape;
      const top = open[open.length - 1];
      const alone = (this.isOp(i - 1, "(") || this.isOp(i - 1, ",")) && (this.isOp(end, ")") || this.isOp(end, ","));

      if (shape === null || shape[0] !== 1 || shape[1] !== 1) {
        const whole =
          alone && top !== undefined && top.name !== null && (top.arg < 30 ? ((top.mask >> top.arg) & 1) === 1 : top.mask < 0);
        if (!whole) this.flags |= PLACE;
      }
      if (alone && top !== undefined && shape !== null) top.shapes.set(top.arg, shape);
      i = end;
    }

    return open.length === 0;
  }

  /**
   * One reference, name or logical value starting at token `i`. Returns the
   * position after it, null for one that cannot be read, and leaves its shape in
   * `this.shape`.
   */
  private operand(i: number): number | null {
    this.shape = [1, 1];
    let sheet: string | null = null;
    if (this.isOp(i + 1, "!")) {
      sheet = this.sheetName(i);
      if (sheet === null) return null;
      i += 2;
    }

    const first = this.end(i);

    if (this.isOp(i + 1, ":")) {
      i += 2;
      if (this.isOp(i + 1, "!")) {
        // Two!A1:Two!B2
        if (sheet === null || this.sheetName(i) !== sheet) return null;
        i += 2;
      }
      const second = this.end(i);
      if (
        first === null ||
        second === null ||
        (first[0] === null) !== (second[0] === null) ||
        (first[1] === null) !== (second[1] === null)
      ) {
        return null;
      }
      this.range(sheet, first, second);
      return i + 1;
    }

    if (first !== null && first[0] !== null && first[1] !== null) {
      this.range(sheet, first, first);
      return i + 1;
    }

    const token = this.tokens[i];
    if (sheet !== null || token === undefined || token.type !== "IDENT") return null;
    const name = token.value.toLowerCase();
    if (name !== "true" && name !== "false") {
      this.names.push(name);
      this.shape = null;
    }
    return i + 1;
  }

  private range(sheet: string | null, a: End, b: End): void {
    const c1 = Math.min(a[0] ?? 1, b[0] ?? 1);
    const c2 = Math.max(a[0] ?? LAST_COLUMN, b[0] ?? LAST_COLUMN);
    const r1 = Math.min(a[1] ?? 1, b[1] ?? 1);
    const r2 = Math.max(a[1] ?? LAST_ROW, b[1] ?? LAST_ROW);
    this.ranges.push([sheet, c1, r1, c2, r2]);
    this.shape = [c2 - c1 + 1, r2 - r1 + 1];
    if (sheet === null || !a[2] || !b[2]) this.flags |= RELATIVE;
  }

  private end(i: number): End | null {
    const token = this.tokens[i];
    if (token === undefined || (token.type !== "IDENT" && token.type !== "NUMBER")) return null;
    const m = /^(\$?)([A-Za-z]{0,3})(\$?)([0-9]{0,7})$/.exec(token.value);
    if (m === null) return null;
    const [, d1, letters, d2, digits] = m as unknown as [string, string, string, string, string];
    // `$5` puts its one $ in the first group, `A$` has one too many.
    if (letters === "" ? digits === "" || d2 !== "" : digits === "" && d2 !== "") return null;
    let column: number | null = null;
    let row: number | null = null;
    if (letters !== "") {
      column = 0;
      for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
      if (column > LAST_COLUMN) return null;
    }
    if (digits !== "") {
      row = Number(digits);
      if (row < 1 || row > LAST_ROW) return null;
    }
    return [column, row, d1 !== "" && (letters === "" || digits === "" || d2 !== "")];
  }

  /** The sheet named by token `i`, in lower case. Null for another file's, or several. */
  private sheetName(i: number): string | null {
    const token = this.tokens[i];
    if (token === undefined || (token.type !== "SHEET" && token.type !== "IDENT")) return null;
    const name = token.value.startsWith("'") ? token.value.slice(1, -1).replace(/''/g, "'") : token.value;
    return /[[:]/.test(name) ? null : name.toLowerCase();
  }

  private isOp(i: number, value: string): boolean {
    const token = this.tokens[i];
    return token !== undefined && token.type === "OP" && token.value === value;
  }
}
