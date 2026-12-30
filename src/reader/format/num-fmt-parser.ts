import type { DisplayFormat } from "../../schema/types";
import { phpTrim } from "../ods/ns";

export interface NumFmtParsed {
  displayFormat: DisplayFormat;
  decimals?: number;
  currency?: string;
}

/**
 * Reverse of NumFmtBuilder. Mirrors PHP `Reader\Format\NumFmtParser`.
 *
 * A currency is only ever returned WITH its name. A currency without one is what
 * everything downstream shows as US dollars, so a sign this cannot name (`"kr"`)
 * is not a currency here: `parse` returns null and the caller keeps the code.
 *
 * Codes come from untrusted files. Everything here is one pass over the code;
 * don't bring back a pattern like `/\[[^\]]*\]/`, which rescans the rest of the
 * code from every unclosed bracket.
 */
const BUILTIN: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  // 5 to 8, 42 and 44 show the currency of whoever opens the file, which the
  // file does not name. These are the same formats without the sign.
  5: "#,##0 ;(#,##0)",
  6: "#,##0 ;[Red](#,##0)",
  7: "#,##0.00;(#,##0.00)",
  8: "#,##0.00;[Red](#,##0.00)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "mm-dd-yy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yy h:mm",
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@",
};

export const SYMBOL_TO_ISO: Record<string, string> = {
  $: "USD",
  "€": "EUR",
  "£": "GBP",
  "¥": "JPY",
  "₹": "INR",
  "₩": "KRW",
  A$: "AUD",
  C$: "CAD",
  CHF: "CHF",
};

const symbolToIso = (sign: string): string | null =>
  Object.prototype.hasOwnProperty.call(SYMBOL_TO_ISO, sign) ? SYMBOL_TO_ISO[sign]! : null;

/** ISO 4217 codes in use: what tells `"NZD "#,##0` from `"QTY "#,##0`. */
const ISO_4217: ReadonlySet<string> = new Set(
  (
    "AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BRL BSD BTN " +
    "BWP BYN BZD CAD CDF CHF CLP CNY COP CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD " +
    "FKP GBP GEL GHS GIP GMD GNF GTQ GYD HKD HNL HTG HUF IDR ILS INR IQD IRR ISK JMD JOD JPY " +
    "KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD LSL LYD MAD MDL MGA MKD MMK MNT MOP " +
    "MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO NOK NPR NZD OMR PAB PEN PGK PHP PKR PLN PYG QAR " +
    "RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SVC SYP SZL THB TJS TMT " +
    "TND TOP TRY TTD TWD TZS UAH UGX USD UYU UZS VED VES VND VUV WST XAF XCD XCG XOF XPF YER " +
    "ZAR ZMW ZWG"
  ).split(" "),
);

/**
 * Signs several countries share, by the locale (Windows LCID, hex) that settles
 * which one is meant: `[$$-1409]` is New Zealand's. A locale not listed names no
 * currency.
 */
const LOCALE_SIGNS: ReadonlyMap<string, readonly [string, readonly string[]]> = new Map([
  ["409", ["USD", ["$", "US$"]]],
  ["1409", ["NZD", ["$", "NZ$"]]],
  ["C09", ["AUD", ["$", "A$", "AU$"]]],
  ["1009", ["CAD", ["$", "C$", "CA$"]]],
  ["C0C", ["CAD", ["$", "C$", "CA$"]]],
  ["1004", ["SGD", ["$", "S$"]]],
  ["C04", ["HKD", ["$", "HK$"]]],
  ["404", ["TWD", ["$", "NT$"]]],
  ["80A", ["MXN", ["$", "MX$"]]],
  ["809", ["GBP", ["£"]]],
  ["411", ["JPY", ["¥", "￥"]]],
  ["804", ["CNY", ["¥", "￥"]]],
  ["41D", ["SEK", ["kr"]]],
  ["406", ["DKK", ["kr", "kr."]]],
  ["414", ["NOK", ["kr"]]],
  ["40F", ["ISK", ["kr", "kr."]]],
] as [string, [string, string[]]][]);

/** Signs whose currency depends on the country when one is given. */
export const SHARED_SIGNS: readonly string[] = ["$", "£", "¥"];

export const NumFmtParser = {
  parse(formatCode: string | null): NumFmtParsed | null {
    const parsed = describe(formatCode);
    // `decimals` goes to 10. A code with more is kept as it is.
    return (parsed?.decimals ?? 0) > 10 ? null : parsed;
  },

  /** The code of a built-in number format, or undefined for an id that has none. */
  builtin(id: number): string | undefined {
    return BUILTIN[id];
  },

  parseBuiltin(id: number): NumFmtParsed | null {
    const code = BUILTIN[id];
    if (code === undefined) return null;
    return NumFmtParser.parse(code);
  },

  /**
   * The currency a code names, when it is certain; null otherwise. For a code
   * `parse` does not describe (`[$NZ$-1409]#,##0.00`, `#,##0.00 "€"`), so the
   * reader can say which currency it is beside the code it keeps. `"kr"` alone
   * is four countries' sign and names none.
   */
  currencyOf(code: string): string | null {
    let found: string | null = null;
    for (const [sign, locale] of scan(code).signs) {
      const iso = NumFmtParser.isoOf(sign, locale);
      if (iso === null || iso === found) continue;
      if (found !== null) return null; // two currencies: it names neither
      found = iso;
    }
    return found;
  },

  /**
   * The ISO code of one currency sign, or null when it does not settle one.
   * `locale` is the LCID beside it (`1409` in `[$$-1409]`), when there is one.
   */
  isoOf(raw: string, locale: string | null = null): string | null {
    const sign = phpTrim(raw.replace(/[\u00A0\u202F]/g, " "));
    if (ISO_4217.has(sign)) return sign;

    const iso = symbolToIso(sign);
    if (iso !== null && !(SHARED_SIGNS.includes(sign) && locale !== null)) return iso;
    if (locale === null) return null;

    const known = LOCALE_SIGNS.get(stripZeros(locale).toUpperCase());
    return known !== undefined && known[1].includes(sign) ? known[0] : null;
  },
};

function describe(formatCode: string | null): NumFmtParsed | null {
  if (formatCode === null) return null;
  const code = formatCode;

  if (code === "" || code === "General" || code === "@") {
    return { displayFormat: code === "@" ? "text" : "auto" };
  }

  if (looksLikeDate(code)) {
    return { displayFormat: hasTimeComponent(code) ? "datetime" : "date" };
  }

  // A number or a percentage exactly as NumFmtBuilder writes it. A negative
  // section that only repeats it behind a minus shows the same.
  const m = /^(#,##0(?:\.0+)?|0(?:\.0+)?%)(?:;-\1)?$/.exec(code);
  if (m) return { displayFormat: m[1]!.endsWith("%") ? "percentage" : "number", decimals: decimalsAfter(code) };

  const currency = writtenCurrency(code);
  if (currency !== null) return { displayFormat: "currency", decimals: decimalsAfter(code), currency };

  return null;
}

function stripZeros(s: string): string {
  let i = 0;
  while (s[i] === "0") i++;
  return s.slice(i);
}

/** The currency of a code in the shape NumFmtBuilder writes, or null. */
function writtenCurrency(code: string): string | null {
  let iso: string;
  let token: string;
  if (code.startsWith('"')) {
    const end = code.indexOf('"', 1);
    if (end === -1) return null;
    const text = code.slice(1, end);
    const known = symbolToIso(text);
    if (known === null && !/^[A-Z]{3} $/.test(text)) return null;
    iso = known ?? text.slice(0, 3);
    // `"CHF "#,##0`: the writer has a sign for this one, so it would show as
    // something else (`CHF5`, `$5` for `"USD "`). The code is kept.
    if (known === null && (iso === "CNY" || Object.values(SYMBOL_TO_ISO).includes(iso))) return null;
    token = code.slice(0, end + 1);
  } else if (code.startsWith("[$¥-804]")) {
    iso = "CNY";
    token = "[$¥-804]";
  } else {
    return null;
  }

  // Three letters are a currency when they are a known one, or when the code is
  // exactly the two sections the writer emits for any code.
  const rest = code.slice(token.length);
  if (!rest.startsWith("#,##0")) return null;
  let length = 5;
  if (rest[5] === ".") {
    length = 6;
    while (rest[length] === "0") length++;
    if (length === 6) return null;
  }
  const negative = rest.slice(length);
  if (negative === "") return ISO_4217.has(iso) ? iso : null;
  return negative === ";-" + token + rest.slice(0, length) ? iso : null;
}

/**
 * One pass over a code: `bare` is the code without its literal text, padding and
 * brackets; `signs` is every candidate for a currency sign in the first section,
 * with the locale written beside it.
 */
function scan(code: string): { bare: string; signs: [string, string | null][] } {
  let bare = "";
  const signs: [string, string | null][] = [];
  let first = true;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"' || ch === "[") {
      const end = code.indexOf(ch === '"' ? '"' : "]", i + 1);
      if (end === -1) break;
      const text = code.slice(i + 1, end);
      if (ch === "[" && /^(h+|m+|s+)$/i.test(text)) {
        bare += text; // elapsed time, `[h]:mm`
      } else if (first) {
        if (ch === '"') {
          signs.push([text, null]);
        } else if (text.startsWith("$")) {
          const dash = text.indexOf("-");
          // Excel always writes the locale. Without one a shared sign (`[$$]`)
          // has not said whose it is.
          signs.push(dash === -1 ? [text.slice(1), ""] : [text.slice(1, dash), text.slice(dash + 1)]);
        }
      }
      i = end;
    } else if (ch === "_" || ch === "*") {
      i++;
    } else if (ch === ";") {
      first = false;
      bare += ch;
    } else {
      const escaped = ch === "\\";
      const sign = code[escaped ? i + 1 : i];
      if (sign !== undefined && "$€£¥₹₩".includes(sign)) {
        if (first) signs.push([sign, null]);
        if (escaped) i++;
      } else if (escaped) {
        i++;
      } else {
        bare += ch;
      }
    }
  }
  return { bare, signs };
}

function looksLikeDate(code: string): boolean {
  return /[ymd]/i.test(scan(code).bare);
}

function hasTimeComponent(code: string): boolean {
  const stripped = scan(code).bare;
  return /[hHsS]/.test(stripped) || stripped.toLowerCase().includes("mm:");
}

function decimalsAfter(code: string): number {
  const section = code.split(";")[0]!;
  const m = /0\.(0+)/.exec(section);
  return m ? m[1]!.length : 0;
}
