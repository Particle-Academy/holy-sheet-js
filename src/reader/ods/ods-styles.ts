import { CellFormat } from "../../workbook/cell-format";
import type { DisplayFormat } from "../../schema/types";
import { NumFmtParser, SHARED_SIGNS } from "../format/num-fmt-parser";
import { DATE_CODES } from "../../writer/format/num-fmt-builder";
import { utf8Length } from "../../util";
import type { XmlNode } from "../xml";
import { NS, asciiLower, attr, child, childrenIn, ownText, phpInt, phpIsNumeric, phpTrim } from "./ns";

interface DataFormat {
  displayFormat?: DisplayFormat;
  decimals?: number;
  currency?: string;
  /** The code that shows a currency whose sign names no currency. */
  formatCode?: string;
  builtinFormat?: number;
}

/**
 * `number:country` on a currency sign -> the LCID NumFmtParser.isoOf() knows the
 * country's sign by. Any other country is "", which settles no shared sign: `$`
 * with country AR is not US dollars.
 */
const COUNTRY_LOCALES: ReadonlyMap<string, string> = new Map([
  ["US", "409"], ["NZ", "1409"], ["AU", "C09"], ["CA", "1009"], ["SG", "1004"], ["HK", "C04"],
  ["TW", "404"], ["MX", "80A"], ["GB", "809"], ["JP", "411"], ["CN", "804"], ["SE", "41D"],
  ["DK", "406"], ["NO", "414"], ["IS", "40F"],
]);

/**
 * What a style says for itself, or by inheritance: `undefined` where neither it
 * nor an ancestor says anything, which is not the same as a null they do say.
 */
interface Said {
  weight?: string;
  slant?: string;
  size?: string;
  align?: string;
  alignSource?: string;
  background?: string;
  color?: string | null;
  top?: string | null;
  right?: string | null;
  bottom?: string | null;
  left?: string | null;
  dataStyle?: string;
}

interface Resolved {
  bold: boolean;
  italic: boolean;
  textAlign: string | null;
  color: string | null;
  backgroundColor: string | null;
  fontSize: number | null;
  borderTop: string | null;
  borderRight: string | null;
  borderBottom: string | null;
  borderLeft: string | null;
  data: DataFormat | null;
}

/**
 * Cell styles and data styles -> `CellFormat`. Mirrors PHP `Reader\Ods\OdsStyles`,
 * where what is and is not mapped is documented.
 *
 * A cell's style is found in content.xml's automatic styles, then styles.xml's
 * common styles, and inherits along `style:parent-style-name` down to the
 * table-cell `style:default-style`. The nearest style that sets a property wins.
 */
export class OdsStyles {
  private readonly automatic = new Map<string, XmlNode>();
  private readonly common = new Map<string, XmlNode>();
  private defaultStyle: XmlNode | null = null;
  private readonly dataStyles = new Map<string, XmlNode>();
  private readonly resolved = new Map<string, Resolved>();
  private readonly said = new Map<string, Said>();
  private readonly dataFormats = new Map<string, DataFormat | null>();
  private readonly formats = new Map<string, CellFormat | null>();
  private readonly defaultFontSize: number | null;

  constructor(content: XmlNode | null, styles: XmlNode | null) {
    if (content) this.index(child(content, NS.OFFICE, "automatic-styles"), this.automatic);
    if (styles) {
      this.index(child(styles, NS.OFFICE, "styles"), this.common);
      this.index(child(styles, NS.OFFICE, "automatic-styles"), this.common);
    }
    this.defaultFontSize = this.properties("Default").fontSize;
  }

  /**
   * The format of one cell.
   *
   * @param styleName  the cell's effective style (cell, row default, column default, or "Default")
   * @param valueType  office:value-type
   * @param currency   office:currency, the ISO code a currency value carries
   * @param dateHasTime whether an office:date-value carries a time of day
   */
  cellFormat(styleName: string, valueType: string | null, currency: string | null, dateHasTime: boolean): CellFormat | null {
    const key = JSON.stringify([styleName, valueType, valueType === "currency" ? currency : null, dateHasTime]);
    let format = this.formats.get(key);
    if (format === undefined) {
      format = this.buildFormat(styleName, valueType, currency, dateHasTime);
      this.formats.set(key, format);
    }
    return format;
  }

  private buildFormat(styleName: string, valueType: string | null, currency: string | null, dateHasTime: boolean): CellFormat | null {
    const p = this.properties(styleName);
    let data: DataFormat | null = p.data;
    const display = data?.displayFormat ?? null;

    // The value type says what the value IS; the data style only says how it is shown.
    switch (valueType) {
      case "date":
        if (display !== "date" && display !== "datetime") data = { displayFormat: dateHasTime ? "datetime" : "date" };
        break;
      case "time":
        if (display !== "datetime") data = { displayFormat: "datetime" };
        break;
      case "percentage":
        if (display !== "percentage" && !data?.formatCode?.includes("%")) {
          data = { displayFormat: "percentage", ...(data?.decimals !== undefined ? { decimals: data.decimals } : {}) };
        }
        break;
      case "currency":
        // Only when the file names the currency. Without a name the style's own
        // format stands: a currency nobody named is what every consumer shows as
        // US dollars.
        if (currency !== null && currency !== "") {
          data = { displayFormat: "currency", ...(data?.decimals !== undefined ? { decimals: data.decimals } : {}), currency };
        }
        break;
    }

    const format = new CellFormat({
      bold: p.bold,
      italic: p.italic,
      textAlign: p.textAlign,
      displayFormat: data?.displayFormat ?? null,
      // A code carries its own decimal places.
      decimals: data?.formatCode !== undefined ? null : (data?.decimals ?? null),
      color: p.color,
      backgroundColor: p.backgroundColor,
      fontSize: p.fontSize !== null && p.fontSize !== this.defaultFontSize ? p.fontSize : null,
      borderTop: p.borderTop,
      borderRight: p.borderRight,
      borderBottom: p.borderBottom,
      borderLeft: p.borderLeft,
      currency: data?.currency ?? null,
      formatCode: data?.formatCode ?? null,
      builtinFormat: data?.builtinFormat ?? null,
    });

    return format.isEmpty() ? null : format;
  }

  private index(container: XmlNode | undefined, into: Map<string, XmlNode>): void {
    if (!container) return;

    for (const el of childrenIn(container, NS.STYLE)) {
      const family = attr(el, NS.STYLE, "family") ?? "";
      if (el.name === "default-style" && family === "table-cell") {
        this.defaultStyle ??= el;
      } else if (el.name === "style" && family === "table-cell") {
        const name = attr(el, NS.STYLE, "name") ?? "";
        if (!into.has(name)) into.set(name, el);
      }
    }
    for (const el of childrenIn(container, NS.NUMBER)) {
      const name = attr(el, NS.STYLE, "name") ?? "";
      if (!this.dataStyles.has(name)) this.dataStyles.set(name, el);
    }
  }

  /** What the style a cell names says with all it inherits. It is normally automatic; a parent is always common. */
  private sayings(name: string): Said {
    const el = this.automatic.get(name);
    if (el === undefined || !this.common.has(name)) return this.inherited(name);
    return { ...this.inherited(parentOf(el)), ...own(el) };
  }

  /**
   * What a parent style says with all it inherits itself: each value from the
   * nearest style that sets it, ending with the default style. Every style is
   * worked out once, from its parent's answer. Walking each cell's ancestors to
   * the end instead took time that grew with the square of a chain of styles.
   */
  private inherited(name: string): Said {
    // The ancestors no answer is known for yet, nearest first.
    const chain: Array<[name: string, el: XmlNode]> = [];
    const place = new Map<string, number>();
    let said = this.said.get(name);
    while (said === undefined) {
      const loop = place.get(name);
      if (loop !== undefined) {
        // Styles that are each other's ancestors: each has what the others say
        // from where it stands, so the loop is gone through twice.
        chain.push(...chain.slice(loop));
        break;
      }
      const el = this.common.get(name) ?? this.automatic.get(name);
      if (el === undefined) break;
      place.set(name, chain.length);
      chain.push([name, el]);
      name = parentOf(el);
      said = this.said.get(name);
    }
    said ??= this.defaultStyle ? own(this.defaultStyle) : {};
    for (const [style, el] of chain.reverse()) {
      said = { ...said, ...own(el) };
      this.said.set(style, said);
    }
    return said;
  }

  private properties(name: string): Resolved {
    const cached = this.resolved.get(name);
    if (cached) return cached;

    const said = this.sayings(name);
    const { weight, slant, size } = said;

    const sizeMatch = size !== undefined ? /^([0-9]*\.?[0-9]+)pt$/.exec(size) : null;
    const resolved: Resolved = {
      bold: weight !== undefined && (weight === "bold" || (phpIsNumeric(weight) && phpInt(weight) >= 600)),
      italic: slant === "italic" || slant === "oblique",
      textAlign: textAlign(said),
      color: said.color ?? null,
      backgroundColor: said.background === undefined || said.background === "transparent" ? null : hex(said.background),
      fontSize: sizeMatch ? Math.trunc(parseFloat(sizeMatch[1]!)) : null,
      borderTop: said.top ?? null,
      borderRight: said.right ?? null,
      borderBottom: said.bottom ?? null,
      borderLeft: said.left ?? null,
      data: this.dataFormat(said.dataStyle ?? null, 0),
    };
    this.resolved.set(name, resolved);
    return resolved;
  }

  /** A data style -> displayFormat, decimals, currency. */
  private dataFormat(name: string | null, depth: number): DataFormat | null {
    if (name === null || depth > 4) return null;
    // Once for each style and depth: styles whose maps name each other would
    // otherwise be read again for every way through them.
    const key = `${depth} ${name}`;
    let format = this.dataFormats.get(key);
    if (format === undefined) {
      format = this.readDataFormat(name, depth);
      this.dataFormats.set(key, format);
    }
    return format;
  }

  private readDataFormat(name: string, depth: number): DataFormat | null {
    const el = this.dataStyles.get(name);
    if (!el) return null;

    // LibreOffice writes a signed format as the NEGATIVE sub-format with a map
    // to the positive one; the positive one is the format as authored.
    for (const map of childrenIn(el, NS.STYLE)) {
      if (map.name !== "map") continue;
      const condition = (attr(map, NS.STYLE, "condition") ?? "").replace(/[ \t\n\r\f\v]+/g, "");
      if (condition === "value()>=0" || condition === "value()>0") {
        const mapped = this.dataFormat(attr(map, NS.STYLE, "apply-style-name") ?? "", depth + 1);
        if (mapped !== null) return this.signedFormat(el, mapped);
      }
    }

    const parts = childrenIn(el, NS.NUMBER);
    const has = (local: string): boolean => parts.some((p) => p.name === local);
    const number = parts.find((p) => p.name === "number");
    let decimals: number | null = null;
    if (number) {
      const places = attr(number, NS.NUMBER, "decimal-places") ?? attr(number, NS.NUMBER, "min-decimal-places");
      // Bounded: the writer writes one zero for each.
      decimals = places !== undefined ? Math.max(0, Math.min(10, phpInt(places))) : null;
    }

    switch (el.name) {
      case "number-style": {
        if (has("scientific-number") || has("fraction")) return null;
        // A currency written as literal text around a number: "$#,##0.00"
        // converted from xlsx arrives this way, not as a currency-style.
        for (const text of parts.filter((p) => p.name === "text")) {
          const iso = NumFmtParser.isoOf(ownText(text).replace(/[-()"\u00A0]/g, ""));
          if (iso !== null) return { displayFormat: "currency", decimals: decimals ?? 0, currency: iso };
        }
        if (!number) return null;
        return exactly(el, { displayFormat: "number", decimals: decimals ?? 0 });
      }
      case "percentage-style":
        return exactly(el, { displayFormat: "percentage", decimals: decimals ?? 0 });
      case "currency-style": {
        const element = parts.find((p) => p.name === "currency-symbol");
        const symbol = phpTrim(ownText(element));
        if (symbol !== "") {
          const country = attr(element, NS.NUMBER, "country");
          // The element says it is a currency, so three letters are one.
          const iso = /^[A-Z]{3}$/.test(symbol)
            ? symbol
            : NumFmtParser.isoOf(symbol, country !== undefined ? (COUNTRY_LOCALES.get(country) ?? "") : null);
          if (iso !== null) return { displayFormat: "currency", decimals: decimals ?? 0, currency: iso };
          const code = codeOf(el, decimals ?? 0);
          if (code !== null) return { formatCode: code, decimals: decimals ?? 0 };
        }
        return { displayFormat: "number", decimals: decimals ?? 0 };
      }
      case "date-style":
        return dateFormat(el, ["hours", "minutes", "seconds", "am-pm"].some(has) ? "datetime" : "date");
      case "time-style":
        return dateFormat(el, "datetime");
      case "text-style":
        return { displayFormat: "text" };
      default: // boolean-style, and anything newer than this reader
        return null;
    }
  }

  /**
   * A number or percentage style whose negatives (and zeros) have a style of
   * their own, as a code with a section for each: `#,##0;(#,##0)`. A negative
   * that is the positive behind a minus needs none.
   */
  private signedFormat(el: XmlNode, positive: DataFormat): DataFormat {
    const numeric = (node: XmlNode | undefined): node is XmlNode => node?.name === "number-style" || node?.name === "percentage-style";
    if (!numeric(el) || positive.currency !== undefined) return positive;
    const maps = new Map<string, XmlNode | undefined>();
    for (const map of childrenIn(el, NS.STYLE)) {
      if (map.name !== "map") continue;
      const condition = (attr(map, NS.STYLE, "condition") ?? "").replace(/[ \t\n\r\f\v]+/g, "");
      if (!maps.has(condition)) maps.set(condition, this.dataStyles.get(attr(map, NS.STYLE, "apply-style-name") ?? ""));
    }
    const sections = maps.get("value()>=0") ? [maps.get("value()>=0"), el] : [maps.get("value()>0"), maps.get("value()<0"), el];

    const codes: string[] = [];
    for (const [i, section] of sections.entries()) {
      const code = numeric(section) ? codeOf(section) : null;
      if (code === null || code === "") return positive;
      const color = i > 0 ? attr(child(section!, NS.STYLE, "text-properties"), NS.FO, "color") : undefined;
      codes.push((color?.toLowerCase() === "#ff0000" ? "[Red]" : "") + code);
    }
    if (codes.length === 2 && codes[1] === '"-"' + codes[0]) return positive;
    const code = codes.join(";");
    return utf8Length(code) <= 255 ? { formatCode: code, decimals: positive.decimals ?? 0 } : positive;
  }
}

/** A date or time style, with its layout when that is not the writer's own. */
function dateFormat(el: XmlNode, df: "date" | "datetime"): DataFormat {
  const month = childrenIn(el, NS.NUMBER).find((p) => p.name === "month");
  if (attr(el, NS.NUMBER, "automatic-order") === "true" && attr(month, NS.NUMBER, "textual") !== "true") {
    // In the order of whoever opens the file.
    return { displayFormat: df, builtinFormat: df === "date" ? 14 : 22 };
  }
  const code = dateCodeOf(el);
  return code === null || code === DATE_CODES[df] || NumFmtParser.parse(code)?.displayFormat !== df
    ? { displayFormat: df }
    : { displayFormat: df, formatCode: code };
}

/** A date or time style as a number-format code; null for one no code describes (an era, a week number). */
function dateCodeOf(el: XmlNode): string | null {
  // Hours that go past 24 are in brackets, in the first part alone.
  let elapsed = attr(el, NS.NUMBER, "truncate-on-overflow") === "false";
  let code = "";
  for (const part of childrenIn(el, NS.NUMBER)) {
    const long = attr(part, NS.NUMBER, "style") === "long";
    let letters: string;
    switch (part.name) {
      case "text": {
        const text = ownText(part).replace(/"/g, "");
        code += /^[-/:., ]*$/.test(text) ? text : `"${text}"`;
        continue;
      }
      case "day":
        letters = long ? "dd" : "d";
        break;
      case "day-of-week":
        letters = long ? "dddd" : "ddd";
        break;
      case "month":
        letters = (attr(part, NS.NUMBER, "textual") === "true" ? "mm" : "") + (long ? "mm" : "m");
        break;
      case "year":
        letters = long ? "yyyy" : "yy";
        break;
      case "hours":
        letters = long ? "hh" : "h";
        break;
      case "minutes":
        letters = long ? "mm" : "m";
        break;
      case "seconds":
        letters = long ? "ss" : "s";
        break;
      case "am-pm":
        letters = "AM/PM";
        break;
      default:
        return null;
    }
    if (elapsed && (part.name === "hours" || part.name === "minutes" || part.name === "seconds")) {
      letters = `[${letters}]`;
      elapsed = false;
    }
    code += letters;
    // Excel shows thousandths at most.
    const places = part.name === "seconds" ? Math.max(0, Math.min(3, phpInt(attr(part, NS.NUMBER, "decimal-places") ?? "0"))) : 0;
    if (places > 0) code += "." + "0".repeat(places);
  }
  return code !== "" && utf8Length(code) <= 255 ? code : null;
}

/**
 * A number or percentage style as the displayFormat that shows the same, or else
 * as its number-format code: one without a thousands separator is not `number`,
 * which has one. `fallback` is for a style too long to be a code.
 */
function exactly(el: XmlNode, fallback: DataFormat): DataFormat {
  const code = codeOf(el);
  if (code === null) return fallback;
  // The places too, for a cell whose value says it is a percentage or a currency.
  return NumFmtParser.parse(code) ?? { formatCode: code, decimals: fallback.decimals };
}

function parentOf(style: XmlNode): string {
  return attr(style, NS.STYLE, "parent-style-name") ?? "";
}

/** What one style element says itself. A key is only there when it says something. */
function own(el: XmlNode): Said {
  const out: Said = {};
  const dataStyle = attr(el, NS.STYLE, "data-style-name") ?? "";
  if (dataStyle !== "") out.dataStyle = dataStyle;

  const text = child(el, NS.STYLE, "text-properties");
  const cell = child(el, NS.STYLE, "table-cell-properties");
  const set = (key: "weight" | "slant" | "size" | "align" | "alignSource" | "background", value: string | undefined): void => {
    if (value !== undefined) out[key] = phpTrim(value);
  };
  set("weight", attr(text, NS.FO, "font-weight"));
  set("slant", attr(text, NS.FO, "font-style"));
  set("size", attr(text, NS.FO, "font-size"));
  set("align", attr(child(el, NS.STYLE, "paragraph-properties"), NS.FO, "text-align"));
  set("alignSource", attr(cell, NS.STYLE, "text-align-source"));
  set("background", attr(cell, NS.FO, "background-color"));

  // "Automatic" colour: whatever the viewer's window text is. No fixed colour.
  const color = attr(text, NS.FO, "color");
  if (attr(text, NS.STYLE, "use-window-font-color") === "true") out.color = null;
  else if (color !== undefined) out.color = hex(color);

  for (const side of ["top", "right", "bottom", "left"] as const) {
    const raw = attr(cell, NS.FO, `border-${side}`) ?? attr(cell, NS.FO, "border");
    if (raw !== undefined) out[side] = border(raw);
  }
  return out;
}

function border(raw: string): string | null {
  const value = asciiLower(phpTrim(raw));
  if (value === "" || /\b(none|hidden)\b/.test(value)) return null;
  const m = /#([0-9a-f]{6})\b/.exec(value);
  return m ? "#" + m[1]!.toUpperCase() : "#000000";
}

function textAlign(said: Said): string | null {
  // text-align-source="value-type" means "align by what the value is": the
  // stored fo:text-align is not in effect.
  if (said.alignSource === "value-type") return null;

  const { align } = said;
  if (align === undefined || align === "") return null;
  if (align === "start") return "left";
  if (align === "end") return "right";
  return align;
}

function hex(value: string): string | null {
  const m = /^#([0-9a-fA-F]{6})$/.exec(phpTrim(value));
  return m ? "#" + m[1]!.toUpperCase() : null;
}

/**
 * A data style as the number-format code that shows the same thing: its texts and
 * sign as literals around the number, in the order they stand. Null for one no
 * code of this kind describes. `places` is the decimal places of a number that
 * sets none; null shows it as General does.
 */
function codeOf(el: XmlNode, places: number | null = null): string | null {
  const percent = el.name === "percentage-style";
  let isPercent = false;
  let code = "";
  for (const part of childrenIn(el, NS.NUMBER)) {
    if (part.name === "scientific-number" || part.name === "fraction") return null;
    if (part.name === "text" || part.name === "currency-symbol") {
      // A literal cannot hold a quote; nothing else in it is special.
      const text = ownText(part).replace(/"/g, "");
      if (percent && phpTrim(text) === "%") {
        code += text === "%" ? "%" : '" "%';
        isPercent = true;
        continue;
      }
      const sign = phpTrim(text);
      if (part.name === "currency-symbol" && SHARED_SIGNS.includes(sign)) {
        // Quoted, a `$` would be read back as US dollars.
        code += `[$${sign}]`;
      } else if (text !== "") {
        // Neighbouring texts are one literal.
        code = code.endsWith('"') ? `${code.slice(0, -1)}${text}"` : `${code}"${text}"`;
      }
    } else if (part.name === "number") {
      const least = attr(part, NS.NUMBER, "min-decimal-places");
      const set = attr(part, NS.NUMBER, "decimal-places") ?? least;
      const integers = attr(part, NS.NUMBER, "min-integer-digits");
      // Bounded: a file may ask for any number of digits.
      const between = (n: number, max: number): number => Math.max(0, Math.min(max, n));
      let decimals = set !== undefined ? between(phpInt(set), 10) : places;
      const digits = integers !== undefined ? between(phpInt(integers), 20) : 1;
      const grouping = attr(part, NS.NUMBER, "grouping") === "true";
      if (decimals === null) {
        if (digits <= 1 && !grouping) {
          code += "General";
          continue;
        }
        decimals = 0;
      }
      const integer = "0".repeat(digits).padStart(grouping ? 4 : 1, "#");
      code += grouping ? `${integer.slice(0, -3)},${integer.slice(-3)}` : integer;
      const zeros = least !== undefined ? between(phpInt(least), decimals) : decimals;
      if (decimals > 0) code += "." + "0".repeat(zeros) + "#".repeat(decimals - zeros);
    }
  }
  return utf8Length(code) <= 255 && isPercent === percent ? code : null;
}
