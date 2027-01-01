import type { Cell } from "./cell";
import { CellAddress } from "./cell-address";
import type { CellComment } from "./cell-comment";
import type { MergedRegion } from "./merged-region";
import type { ChartRange } from "./chart-range";
import type { NormalizedValidation } from "../schema/data-validations";

/** How a sheet prints. Mirrors the PHP `Sheet::$print` array. */
export interface PrintSetup {
  orientation: "portrait" | "landscape" | null;
  fitToWidth: boolean;
  /** One page wide AND tall. */
  fitToPage: boolean;
  footer: { left: string; center: string; right: string } | null;
}

/** A native chart, normalised. Mirrors the PHP `Sheet::$charts` entries. */
export interface NormalizedChart {
  type: "column" | "bar" | "line" | "pie";
  title: string | null;
  categories: ChartRange | null;
  series: { name: string | null; values: ChartRange; color: string | null; points: { index: number; color: string }[] }[];
  /** [col, row], both 0-based. */
  from: [number, number];
  to: [number, number];
  legend: boolean | null;
  dataLabels: boolean;
  format: string | null;
}

/** A worksheet. Mirrors PHP `Workbook\Sheet`. Cells are an A1-keyed map. */
export class Sheet {
  constructor(
    readonly name: string,
    readonly cells: Map<string, Cell> = new Map(),
    readonly mergedRegions: MergedRegion[] = [],
    readonly columnWidths: Map<number, number> = new Map(),
    readonly frozenRows: number = 0,
    readonly frozenCols: number = 0,
    /** 1-based row number → pixels. */
    readonly rowHeights: Map<number, number> = new Map(),
    readonly print: PrintSetup | null = null,
    readonly charts: NormalizedChart[] = [],
    /** Data validation rules in normal form: column rules first, then the sheet's own list. */
    readonly dataValidations: NormalizedValidation[] = [],
    readonly state: "visible" | "hidden" | "veryHidden" = "visible",
    /** 1-based row numbers; sorted and unique. */
    readonly hiddenRows: number[] = [],
    /** 0-based column indexes; sorted and unique. */
    readonly hiddenColumns: number[] = [],
  ) {}

  withCharts(charts: NormalizedChart[]): Sheet {
    return this.with({ charts });
  }

  /** Copy internal sheet fields without dropping visibility when charts are added. */
  with(changes: Partial<Sheet>): Sheet {
    const s = { ...this, ...changes };
    return new Sheet(s.name, s.cells, s.mergedRegions, s.columnWidths, s.frozenRows, s.frozenCols,
      s.rowHeights, s.print, s.charts, s.dataValidations, s.state, s.hiddenRows, s.hiddenColumns);
  }

  /** Last occupied row and 0-based column (cells and merges); [0, -1] if empty. */
  extent(): [number, number] {
    let row = 0, col = -1;
    const touch = (address: string) => {
      const m = /^([A-Z]+)([0-9]+)$/.exec(address);
      if (m) { row = Math.max(row, Number(m[2])); col = Math.max(col, CellAddress.index(m[1]!)); }
    };
    for (const address of this.cells.keys()) touch(address);
    for (const merge of this.mergedRegions) { touch(merge.start); touch(merge.end); }
    return [row, col];
  }

  /** rowNumber → (colLetter → Cell), sorted by ascending row number. */
  rows(): Map<number, Map<string, Cell>> {
    const rows = new Map<number, Map<string, Cell>>();
    for (const [address, cell] of this.cells) {
      const m = /^([A-Z]+)(\d+)$/.exec(address);
      if (!m) continue;
      const rowNum = parseInt(m[2]!, 10);
      let row = rows.get(rowNum);
      if (!row) {
        row = new Map();
        rows.set(rowNum, row);
      }
      row.set(m[1]!, cell);
    }
    return new Map([...rows.entries()].sort((a, b) => a[0] - b[0]));
  }

  hasComments(): boolean {
    for (const c of this.cells.values()) if (c.comment !== null) return true;
    return false;
  }

  comments(): { address: string; comment: CellComment }[] {
    const out: { address: string; comment: CellComment }[] = [];
    for (const c of this.cells.values()) {
      if (c.comment !== null) out.push({ address: c.address, comment: c.comment });
    }
    return out;
  }
}
