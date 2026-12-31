import { isPlainObject, typeOf } from "../util";
import { CellAddress } from "../workbook/cell-address";

const HINT = 'A merged region is an object: {"start":"A1","end":"D1"}. Use A1 cell addresses on this sheet.';
type Problem = [string, string, string, unknown, string];

/** The same merge-address contract at validation and at reader export. */
export class MergedRegions {
  static isAddress(value: unknown): boolean {
    const cell = typeof value === "string" ? CellAddress.parse(value) : null;
    return cell !== null && cell[0] <= 16383 && cell[1] >= 1 && cell[1] <= 1048576;
  }

  static problems(list: unknown): Problem[] {
    // PHP decodes both [] and {} as its empty array, as for dataValidations.
    if (!Array.isArray(list) && !(isPlainObject(list) && Object.keys(list).length === 0)) {
      return [["", "a list of merged regions", typeOf(list), list,
        'mergedRegions is a list: [{"start":"A1","end":"D1"}].']];
    }
    const out: Problem[] = [];
    (Array.isArray(list) ? list : []).forEach((merge: unknown, k: number) => {
      if (!isPlainObject(merge) && !(Array.isArray(merge) && merge.length === 0)) {
        out.push([`[${k}]`, "object {start, end}", typeOf(merge), merge, HINT]);
        return;
      }
      for (const key of ["start", "end"] as const) {
        const address = (merge as Record<string, unknown>)[key] ?? null;
        if (!this.isAddress(address)) out.push([`[${k}].${key}`, "an A1 cell address", typeOf(address), address, HINT]);
      }
    });
    return out;
  }
}
