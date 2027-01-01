/**
 * Public input schema + result types. Mirrors the PHP package's array shapes.
 * Inputs are intentionally permissive (agents emit loose JSON) — the Validator
 * is the gate, not the type system.
 */

export type ThemeKey = "default" | "minimal" | "plain" | "business";

export type ColumnType =
  | "auto"
  | "string"
  | "number"
  | "integer"
  | "boolean"
  | "date"
  | "datetime"
  | "currency"
  | "percent"
  | "formula";

export interface ColumnSchema {
  header: string;
  type?: ColumnType;
  currency?: string;
  decimals?: number;
  format?: string;
  width?: number;
}

export type DisplayFormat =
  | "auto"
  | "text"
  | "number"
  | "date"
  | "datetime"
  | "percentage"
  | "currency";

export interface CellFormatInput {
  bold?: boolean;
  italic?: boolean;
  textAlign?: "left" | "center" | "right";
  displayFormat?: DisplayFormat;
  decimals?: number;
  color?: string;
  backgroundColor?: string;
  fontSize?: number;
  borderTop?: BorderInput | null;
  borderRight?: BorderInput | null;
  borderBottom?: BorderInput | null;
  borderLeft?: BorderInput | null;
  currency?: string;
  /**
   * A raw Excel number-format code (at most 255 bytes), used when there is no
   * `displayFormat`, or as the layout of a date beside one (`dd/mm/yyyy`).
   * `read()` returns it for a format no `displayFormat` describes.
   */
  formatCode?: string;
  /**
   * A date in the layout of whoever opens the file: Excel's built-in format 14
   * (with `displayFormat: "date"`) or 22 (with `"datetime"`).
   */
  builtinFormat?: number;
}

/** A border line style. `thin` is the default, and a bare colour means it. */
export type BorderStyle = "thin" | "medium" | "thick" | "dashed" | "dotted" | "double";

/** One border side: a bare hex colour (a thin line), or a style and colour (thin and black when omitted). */
export type BorderInput = string | { style?: BorderStyle; color?: string };

export interface CommentInput {
  text: string;
  author?: string;
  color?: string;
}

export type CellPrimitive = string | number | boolean | null;

export interface CellData {
  value?: CellPrimitive;
  formula?: string;
  computedValue?: CellPrimitive;
  format?: CellFormatInput;
  comment?: CommentInput;
}

export type RowCell = CellPrimitive | CellData;

export type AggOp = "sum" | "avg" | "count" | "min" | "max";

export interface SheetSchema {
  name: string;
  /** Omit for visible; veryHidden cannot be unhidden from Excel's UI. */
  state?: "visible" | "hidden" | "veryHidden";
  /** 1-based row numbers, up to 1048576. Read clamps to the occupied extent. */
  hiddenRows?: number[];
  /** 0-based column indexes, up to 16383. Read clamps to the occupied extent. */
  hiddenColumns?: number[];
  // row-oriented mode
  columns?: ColumnSchema[];
  rows?: RowCell[][];
  theme?: ThemeKey;
  totals?: Record<string, AggOp | string>;
  // sparse mode
  cells?: Record<string, CellData>;
  // shared
  mergedRegions?: { start: string; end: string }[];
  columnWidths?: Record<number | string, number>;
  frozenRows?: number;
  frozenCols?: number;
  /** 1-based row number → pixels. */
  rowHeights?: Record<number | string, number>;
  print?: {
    orientation?: "portrait" | "landscape";
    fitToWidth?: boolean;
    /** One page wide AND tall: a one-page summary with a chart prints whole. */
    fitToPage?: boolean;
    /** `{page}` / `{pages}` print the page number and count. */
    footer?: { left?: string; center?: string; right?: string };
  };
  /** Native charts drawn over cell ranges; they stay live when the cells change. */
  charts?: ChartSchema[];
}

export interface ChartSchema {
  type: "column" | "bar" | "line" | "pie";
  title?: string;
  /** Axis labels, e.g. "A5:A7" or "'Other sheet'!A5:A7". */
  categories?: string;
  /** points colours single points (0-based within values) to make the finding stand out. */
  series: { name?: string; values: string; color?: string; points?: { index: number; color: string }[] }[];
  /** Top-left and bottom-right cells; defaults to beside the data. */
  position?: { from: string; to: string };
  dataLabels?: boolean;
  legend?: boolean;
  /** Excel number format for the axis and labels, e.g. "$#,##0". */
  format?: string;
}

export interface HolySheetSchema {
  sheets: SheetSchema[];
  meta?: { creator?: string; created?: string };
}

export interface ValidationError {
  path: string;
  expected: string;
  got: string;
  value: unknown;
  hint: string;
}

export interface FormulaProblem {
  sheet: string;
  address: string;
  formula: string;
  error: string;
  hint: string;
}

export interface WriteResult {
  path: string;
  bytes: number;
  sheets: number;
}

export interface RepairResult {
  schema: Record<string, unknown>;
  errors: ValidationError[];
  repairs: string[];
}

/** Options passed through ArrayBuilder / CsvBuilder. */
export interface BuilderOptions {
  theme?: ThemeKey;
  currency?: string;
  totals?: Record<string, AggOp | string>;
  frozenRows?: number;
  frozenCols?: number;
  sheetName?: string;
  // CSV-specific
  delimiter?: string;
  enclosure?: string;
}
