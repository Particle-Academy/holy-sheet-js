import { BORDER_STYLES, CellFormat, LOCALE_DATES } from "../workbook/cell-format";
import { DATE_CODES } from "../writer/format/num-fmt-builder";
import { NumFmtParser, type NumFmtParsed } from "./format/num-fmt-parser";
import { asciiLower, phpTrim } from "./ods/ns";
import type { ReadLimits } from "./read-limits";
import { utf8Length } from "../util";
import { at, el, els, parseXml, type XmlNode } from "./xml";

interface FontRec {
  bold: boolean;
  italic: boolean;
  size: number;
  color: string | null;
}
interface BorderRec {
  top: string | null;
  right: string | null;
  bottom: string | null;
  left: string | null;
  styles: Partial<Record<"top" | "right" | "bottom" | "left", string | null>>;
}

/** Parses xl/styles.xml → (CellFormat | null)[] by xf id. Mirrors PHP `StylesParser`. */
export const StylesParser = {
  /** The styles are counted before any is built (`maxStyles`). */
  parse(stylesXml: string, limits: ReadLimits | null = null): (CellFormat | null)[] {
    limits?.stylesPart("styles", stylesXml, "styles");
    const xml = parseXml(stylesXml);
    if (!xml) return [];

    const numFmts = parseNumFmts(xml);
    const fonts = parseFonts(xml);
    const fills = parseFills(xml);
    const borders = parseBorders(xml);

    // Each code is read once, however many formats use it: a code can be as long
    // as the file, and a million formats can name the same one.
    const codes = new Map<number, { code: string | undefined; parsed: NumFmtParsed | null; foreign: boolean }>();
    const codeOf = (id: number): { code: string | undefined; parsed: NumFmtParsed | null; foreign: boolean } => {
      let known = codes.get(id);
      if (known === undefined) {
        const code = numFmts[id] ?? NumFmtParser.builtin(id);
        known = { code, parsed: code !== undefined ? NumFmtParser.parse(code) : null, foreign: code !== undefined && isForeignCode(code) };
        codes.set(id, known);
      }
      return known;
    };

    const xfs: (CellFormat | null)[] = [];
    for (const xf of els(el(xml, "cellXfs"), "xf")) {
      const fontId = xf.attrs["fontId"] !== undefined ? parseInt(xf.attrs["fontId"], 10) : 0;
      const fillId = xf.attrs["fillId"] !== undefined ? parseInt(xf.attrs["fillId"], 10) : 0;
      const borderId = xf.attrs["borderId"] !== undefined ? parseInt(xf.attrs["borderId"], 10) : 0;
      const numFmtId = xf.attrs["numFmtId"] !== undefined ? parseInt(xf.attrs["numFmtId"], 10) : 0;

      const alignment = el(xf, "alignment");
      const align = alignment && alignment.attrs["horizontal"] !== undefined ? alignment.attrs["horizontal"] : null;

      const font = fonts[fontId] ?? null;
      const fill = fills[fillId] ?? null;
      const border = borders[borderId] ?? null;
      const { code: customCode, parsed: numFmtParsed, foreign: isForeign } = codeOf(numFmtId);
      // A code no displayFormat describes is kept verbatim, so it is reported
      // (and written back) rather than silently lost.
      let foreign = numFmtParsed === null && isForeign ? customCode! : null;
      // A date keeps the layout it has in the file.
      const date = numFmtParsed?.displayFormat;
      let builtinFormat: number | null = null;
      if (date === "date" || date === "datetime") {
        if (numFmts[numFmtId] === undefined && LOCALE_DATES[numFmtId] !== undefined) builtinFormat = numFmtId;
        else if (customCode !== DATE_CODES[date] && isForeign) foreign = customCode!;
      }

      if (xfs.length === 0 && font === null && fill === null && border === null && !numFmtParsed && foreign === null && align === null) {
        xfs.push(null);
        continue;
      }

      xfs.push(buildCellFormat(font, fill, border, numFmtParsed, align, foreign, builtinFormat));
    }

    return xfs;
  },
};

/**
 * Whether a code is one to keep. Excel's own limit is 255 characters, and so is
 * the validator's: a longer one is no format, and is left out.
 */
function isForeignCode(code: string): boolean {
  const trimmed = phpTrim(code);
  return trimmed !== "" && asciiLower(trimmed) !== "general" && code.length <= 255 && utf8Length(code) <= 255;
}

function parseNumFmts(xml: XmlNode): Record<number, string> {
  const map: Record<number, string> = {};
  for (const nf of els(el(xml, "numFmts"), "numFmt")) {
    map[parseInt(nf.attrs["numFmtId"] ?? "0", 10)] = nf.attrs["formatCode"] ?? "";
  }
  return map;
}

function parseFonts(xml: XmlNode): FontRec[] {
  return els(el(xml, "fonts"), "font").map((f) => {
    const sz = el(f, "sz");
    const color = el(f, "color");
    return {
      bold: !!el(f, "b"),
      italic: !!el(f, "i"),
      size: sz ? Math.trunc(Number(at(sz, "val"))) : 11,
      color: color && at(color, "rgb") !== undefined ? argbToHex(at(color, "rgb")!) : null,
    };
  });
}

function parseFills(xml: XmlNode): (string | null)[] {
  return els(el(xml, "fills"), "fill").map((fill) => {
    const pf = el(fill, "patternFill");
    const pattern = pf ? (at(pf, "patternType") ?? "") : "none";
    if (pattern !== "solid") return null;
    const fg = el(pf, "fgColor");
    return fg && at(fg, "rgb") !== undefined ? argbToHex(at(fg, "rgb")!) : null;
  });
}

function parseBorders(xml: XmlNode): BorderRec[] {
  return els(el(xml, "borders"), "border").map((b) => {
    const rec: BorderRec = { top: null, right: null, bottom: null, left: null, styles: {} };
    for (const side of ["top", "right", "bottom", "left"] as const) {
      const sideEl = el(b, side);
      const color = el(sideEl, "color");
      if (sideEl && at(sideEl, "style") !== undefined && at(sideEl, "style") !== "" && color && at(color, "rgb") !== undefined) {
        rec[side] = argbToHex(at(color, "rgb")!);
        // One of the styles the writer has; any other Excel style reads as thin, as it always did.
        const style = at(sideEl, "style")!;
        rec.styles[side] = style !== "thin" && (BORDER_STYLES as readonly string[]).includes(style) ? style : null;
      }
    }
    return rec;
  });
}

function buildCellFormat(
  font: FontRec | null,
  fill: string | null,
  border: BorderRec | null,
  numFmt: NumFmtParsed | null,
  align: string | null,
  formatCode: string | null = null,
  builtinFormat: number | null = null,
): CellFormat {
  return new CellFormat({
    bold: font?.bold ?? false,
    italic: font?.italic ?? false,
    textAlign: align,
    displayFormat: numFmt?.displayFormat ?? null,
    decimals: numFmt?.decimals ?? null,
    color: font?.color ?? null,
    backgroundColor: fill,
    fontSize: font && font.size !== 11 ? font.size : null,
    borderTop: border?.top ?? null,
    borderRight: border?.right ?? null,
    borderBottom: border?.bottom ?? null,
    borderLeft: border?.left ?? null,
    // Beside a kept code: the currency it names, when it is certain about it.
    currency: numFmt?.currency ?? (formatCode !== null && numFmt === null ? NumFmtParser.currencyOf(formatCode) : null),
    formatCode,
    borderTopStyle: border?.styles.top ?? null,
    borderRightStyle: border?.styles.right ?? null,
    borderBottomStyle: border?.styles.bottom ?? null,
    borderLeftStyle: border?.styles.left ?? null,
    builtinFormat,
  });
}

function argbToHex(argb: string): string {
  const a = argb.toUpperCase();
  if (a.length === 8) return "#" + a.slice(2);
  if (a.length === 6) return "#" + a;
  return "#000000";
}
