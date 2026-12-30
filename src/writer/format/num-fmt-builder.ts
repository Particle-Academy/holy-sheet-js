import type { CellFormat } from "../../workbook/cell-format";
import { NumFmtParser } from "../../reader/format/num-fmt-parser";

/** The layout a date has when nothing says otherwise. */
export const DATE_CODES = { date: "yyyy-mm-dd", datetime: "yyyy-mm-dd hh:mm:ss" } as const;

/**
 * Builds the Excel number-format code for a CellFormat. Returns null when no
 * numFmt is needed. Mirrors PHP `Writer\Format\NumFmtBuilder`.
 */
export const NumFmtBuilder = {
  build(format: CellFormat): string | null {
    const df = format.displayFormat;
    const decimals = format.decimals;

    // Excel's own code for text: what is typed into the cell stays as typed.
    if (df === "text") return "@";
    if (df === null || df === "auto") {
      // Decimal places alone round what is shown. A `formatCode` has its own.
      const alone = decimals !== null && (df === "auto" || format.formatCode === null || format.formatCode === "");
      return alone ? (decimals > 0 ? "0." + "0".repeat(decimals) : "0") : null;
    }

    switch (df) {
      case "number":
        return numberFormat(decimals);
      case "percentage":
        return percentFormat(decimals);
      case "currency":
        return currencyFormat(format.currency, decimals);
      case "date":
      case "datetime":
        // A date's own layout (`dd/mm/yyyy`) beside its displayFormat is the one
        // to write, as long as it is a layout for that: a code left over from
        // another displayFormat is not.
        return format.formatCode !== null && NumFmtParser.parse(format.formatCode)?.displayFormat === df ? format.formatCode : DATE_CODES[df];
      default:
        return null;
    }
  },
};

function numberFormat(decimals: number | null): string {
  if (decimals === null || decimals <= 0) return "#,##0";
  return "#,##0." + "0".repeat(decimals);
}

function percentFormat(decimals: number | null): string {
  const d = decimals ?? 1;
  if (d <= 0) return "0%";
  return "0." + "0".repeat(d) + "%";
}

function currencyFormat(currency: string | null, decimals: number | null): string {
  const iso = currency ?? "USD";
  // Yuan and yen share a sign. The locale beside it is what lets a reader tell
  // them apart; both show as "¥".
  const symbol = iso.toUpperCase() === "CNY" ? "[$¥-804]" : `"${currencySymbol(iso)}"`;
  const d = decimals ?? 2;
  const body = d <= 0 ? "#,##0" : "#,##0." + "0".repeat(d);
  return `${symbol}${body};-${symbol}${body}`;
}

function currencySymbol(iso: string): string {
  switch (iso.toUpperCase()) {
    case "USD":
      return "$";
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
      return "¥";
    case "INR":
      return "₹";
    case "AUD":
      return "A$";
    case "CAD":
      return "C$";
    case "CHF":
      return "CHF";
    case "KRW":
      return "₩";
    default:
      return iso + " ";
  }
}
