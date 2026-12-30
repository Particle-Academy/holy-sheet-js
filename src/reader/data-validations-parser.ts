import { DataValidations, DV_OPERATORS, DV_STYLES, DV_TYPES, operand, sourceFormula, type NormalizedValidation } from "../schema/data-validations";
import { xmlTrim } from "../util";
import { CellAddress } from "../workbook/cell-address";
import { ChartRange } from "../workbook/chart-range";
import { DateInverter } from "./format/date-inverter";
import type { ReadLimits } from "./read-limits";
import { at, el, els, type XmlNode } from "./xml";

/**
 * A worksheet's data validations, in the normal form the writer takes. A port
 * of PHP `Reader\DataValidationsParser`, check for check.
 *
 * Both places a file keeps them are read: `<dataValidations>`, and the
 * extension list Excel puts a rule in when it names another sheet. A rule is
 * returned only when the schema can say the same thing; the types it has no
 * name for (time, custom), a bound that is a formula and a list that is computed
 * are LEFT OUT, never approximated. This is the place that would name them if a
 * read ever reports what it left out.
 */

const CELLS = /^(\$?)([A-Z]{1,3})(\$?)([0-9]{1,7})(?::(\$?)([A-Z]{1,3})(\$?)([0-9]{1,7}))?$/i;
const COLUMNS = /^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})$/i;
const ROWS = /^(\$?)([0-9]{1,7}):(\$?)([0-9]{1,7})$/;
const NUMBER = /^[+-]?(?:[0-9]{1,310}(?:\.[0-9]{0,40})?|\.[0-9]{1,40})(?:E[+-]?[0-9]{1,3})?$/i;

/** ASCII lower case, as PHP's strtolower. */
export const lower = (s: string): string => s.replace(/[A-Z]/g, (c) => c.toLowerCase());

/** What a name stands for on one sheet. */
export interface DefinedNames {
  get(name: string): string | undefined;
}

export function parseDataValidations(
  worksheet: XmlNode,
  ownSheet: string,
  sheetNames: string[] | ReadonlySet<string>,
  definedNames: DefinedNames,
  date1904: boolean,
  limits: ReadLimits | null,
): NormalizedValidation[] {
  const elements = [
    ...els(el(worksheet, "dataValidations"), "dataValidation"),
    ...els(el(worksheet, "extLst"), "ext").flatMap((ext) => els(el(ext, "dataValidations"), "dataValidation")),
  ];

  const known = sheetNames instanceof Set ? (sheetNames as ReadonlySet<string>) : new Set(sheetNames);
  const out: NormalizedValidation[] = [];
  for (const node of elements) {
    const cells = at(node, "sqref") ?? el(node, "sqref")?.text ?? "";
    // One rule per range, counted before any is built.
    let count = 0;
    for (const token = /[^ \t\r\n]+/g; token.exec(cells) !== null; ) count++;
    limits?.dataValidations(count);
    if (count === 0) continue;
    const ranges = cells
      .split(/[ \t\r\n]+/)
      .map((range) => (CELLS.test(range) ? DataValidations.sqref(range) : null))
      .filter((sqref): sqref is string => sqref !== null);
    if (ranges.length === 0) continue;
    const rule = ruleOf(node, count === 1 ? ranges[0]! : null, ownSheet, definedNames, date1904);
    if (rule === null) continue;
    const said = DataValidations.toSchema({ sqref: ranges[0]!, ...rule }, ownSheet);
    if (DataValidations.problems(said, ownSheet, known, false, 0).length > 0) continue;
    for (const sqref of ranges) out.push({ sqref, ...rule });
  }
  return out;
}

/** One element in normal form without its `sqref`, or null when the schema cannot say what it does. */
function ruleOf(
  node: XmlNode,
  only: string | null,
  ownSheet: string,
  definedNames: DefinedNames,
  date1904: boolean,
): Omit<NormalizedValidation, "sqref"> | null {
  const type = at(node, "type") ?? "";
  if (!DV_TYPES.includes(type)) return null;
  const style = at(node, "errorStyle") ?? "stop";
  if (!DV_STYLES.includes(style)) return null;

  let operator: string | null = null;
  let formula1: string | null;
  let formula2: string | null = null;
  if (type === "list") {
    formula1 = listFormula(formulaOf(node, "formula1"), only, ownSheet, definedNames);
  } else {
    operator = at(node, "operator") ?? "between";
    if (!DV_OPERATORS.includes(operator)) return null;
    formula1 = bound(formulaOf(node, "formula1"), type, date1904);
    if (operator === "between" || operator === "notBetween") {
      formula2 = bound(formulaOf(node, "formula2"), type, date1904);
      if (formula2 === null) return null;
    }
    if (operator === "between") operator = null;
  }
  if (formula1 === null) return null;

  let prompt: { title: string; text: string } | null = null;
  if (flag(node, "showInputMessage")) {
    prompt = { title: message(node, "promptTitle", 32), text: message(node, "prompt", 255) };
    if (prompt.title === "" && prompt.text === "") prompt = null;
  }

  return {
    type,
    operator,
    formula1,
    formula2,
    allowBlank: flag(node, "allowBlank"),
    hideDropdown: type === "list" && flag(node, "showDropDown"),
    prompt,
    error: {
      // Without showErrorMessage the program refuses nothing: the rule offers
      // its choices and lets any entry stand. `stop` would make it stricter than
      // the file, so it is the style that tells the person and keeps the entry.
      style: flag(node, "showErrorMessage") ? style : "information",
      title: message(node, "errorTitle", 32),
      text: message(node, "error", 225),
    },
  };
}

/** A list's choices as the writer's own formula: the quoted choices, or an absolute range. Null for anything computed. */
function listFormula(formula: string, only: string | null, ownSheet: string, definedNames: DefinedNames): string | null {
  if (formula.length >= 2 && formula.startsWith('"') && formula.endsWith('"')) {
    const inside = formula.slice(1, -1);
    // A quote that is not doubled ends the text: this is an expression.
    if (inside.replace(/""/g, "").includes('"')) return null;
    const choices = inside.split(",").filter((s) => s !== "");
    return choices.length === 0 ? null : '"' + choices.join(",") + '"';
  }
  let range = rangeOf(formula, only, ownSheet);
  if (range === null) {
    // A name for a fixed range of cells is that range. It has to name its sheet
    // and be absolute; a name for a formula is not a range.
    const means = definedNames.get(lower(formula)) ?? "";
    range = means.includes("!") ? rangeOf(means, null, ownSheet) : null;
  }
  return range === null ? null : sourceFormula(range, ownSheet);
}

/**
 * A reference to one block of cells. A relative one (`A1:A5`) moves with each
 * cell the rule covers, so it is a fixed range only where the rule covers a
 * single column (for the letters) or a single row (for the numbers).
 */
function rangeOf(formula: string, only: string | null, ownSheet: string): ChartRange | null {
  let sheet = ownSheet;
  let ref = formula;
  const bang = formula.lastIndexOf("!");
  if (bang >= 0) {
    sheet = formula.slice(0, bang);
    ref = formula.slice(bang + 1);
    if (sheet.length >= 2 && sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    if (sheet === "") return null;
  }

  let letters: [string, string];
  let numbers: [number, number];
  let fixed: [boolean, boolean];
  let m: RegExpExecArray | null;
  if ((m = CELLS.exec(ref)) !== null) {
    letters = [m[2]!, m[6] ?? m[2]!];
    numbers = [Number(m[4]), Number(m[8] ?? m[4])];
    fixed = [m[1] !== "" && (m[5] ?? "$") !== "", m[3] !== "" && (m[7] ?? "$") !== ""];
  } else if ((m = COLUMNS.exec(ref)) !== null) {
    letters = [m[2]!, m[4]!];
    numbers = [1, 1048576];
    fixed = [m[1] !== "" && m[3] !== "", true];
  } else if ((m = ROWS.exec(ref)) !== null) {
    letters = ["A", "XFD"];
    numbers = [Number(m[2]), Number(m[4])];
    fixed = [true, m[1] !== "" && m[3] !== ""];
  } else {
    return null;
  }
  const covers = only === null ? null : ChartRange.parse(only, "");
  if (!fixed[0] && (covers === null || covers.c1 !== covers.c2)) return null;
  if (!fixed[1] && (covers === null || covers.r1 !== covers.r2)) return null;
  const columns = letters.map((l) => CellAddress.index(l));
  if (Math.min(...numbers) < 1 || Math.max(...numbers) > 1048576 || Math.max(...columns) > 16383) return null;
  return new ChartRange(sheet, Math.min(...columns), Math.min(...numbers), Math.max(...columns), Math.max(...numbers));
}

/** A bound as the writer writes it, or null when it is not a plain number of that type. */
function bound(formula: string, type: string, date1904: boolean): string | null {
  if (!NUMBER.test(formula)) return null;
  const n = Number(formula);
  if (!Number.isFinite(n)) return null;
  if (type === "date") {
    const iso = n >= 0 && Number.isInteger(n) && n < 2958466 ? DateInverter.valueOf(n, false, date1904) : null;
    return iso === null ? null : operand(iso, "date");
  }
  const text = operand(n, type);
  // The writer has fourteen decimals: a bound it would change is left out.
  return text !== null && Math.abs(Number(text) - n) <= Math.abs(n) * 1e-12 ? (text === "-0" ? "0" : text) : null;
}

/** A formula's text: `<formula1>`, or the `<xm:f>` inside it in the extension. */
function formulaOf(node: XmlNode, name: string): string {
  const formula = el(node, name);
  return xmlTrim((el(formula, "f") ?? formula)?.text ?? "");
}

/** A message, or "" when it is longer (in characters) than the program itself allows. */
function message(node: XmlNode, name: string, max: number): string {
  // A character an attribute cannot hold is written _xHHHH_ (a line break is _x000a_).
  const text = (at(node, name) ?? "").replace(/_x([0-9A-Fa-f]{4})_/g, (all, hex: string) => {
    const code = parseInt(hex, 16);
    const kept = code === 9 || code === 10 || code === 13 || (code >= 0x20 && code < 0xd800) || (code >= 0xe000 && code < 0xfffe);
    return kept ? String.fromCharCode(code) : all;
  });
  return [...text].length > max ? "" : text;
}

function flag(node: XmlNode, name: string): boolean {
  return ["1", "true"].includes(at(node, name) ?? "");
}
