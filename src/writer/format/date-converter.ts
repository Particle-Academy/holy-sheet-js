/**
 * ISO string / Date → Excel serial number. Mirrors PHP `Writer\Format\DateConverter`.
 * Excel epoch is anchored to 1899-12-30 (accommodating the legacy 1900 leap-year bug).
 */

import { isNumericString } from "../../util";

function parseToUtcMs(value: string): number | null {
  const s = value.trim();
  if (s === "") return null;
  const m =
    /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2})(?:\.\d+)?)?)?\s*(Z|[+-]\d{2}:?\d{2})?$/.exec(
      s,
    );
  if (m) {
    const [, y, mo, d, h, mi, se, tz] = m;
    let ms = Date.UTC(+y!, +mo! - 1, +d!, h ? +h : 0, mi ? +mi : 0, se ? +se : 0);
    if (tz && tz !== "Z") {
      const sign = tz[0] === "-" ? -1 : 1;
      const clean = tz.slice(1).replace(":", "");
      const offMin = sign * (parseInt(clean.slice(0, 2), 10) * 60 + parseInt(clean.slice(2, 4) || "0", 10));
      ms -= offMin * 60000;
    }
    return ms;
  }
  // `Date.parse` finds a date in almost any text with a number: "Room 12" is
  // December 2001. Only what is laid out as a date gets that far.
  if (!/^(\d|sun|mon|tue|wed|thu|fri|sat|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(s) || !/\d{4}/.test(s)) {
    return null;
  }
  const fallback = Date.parse(s);
  return Number.isNaN(fallback) ? null : fallback;
}

export const DateConverter = {
  /**
   * Whether a date cell's value is a date to convert. Text that is not one
   * (`"TBD"`, `"007"`) is text the cell holds: as a serial it would be day zero.
   */
  isDate(value: unknown): value is string | Date {
    return value instanceof Date || (typeof value === "string" && !isNumericString(value.trim()) && parseToUtcMs(value) !== null);
  },

  toSerial(value: string | Date, includeTime = false): number {
    const ts = value instanceof Date ? value.getTime() : parseToUtcMs(value);
    if (ts === null) return 0;
    const epoch = Date.UTC(1899, 11, 30, 0, 0, 0);
    let days = (ts - epoch) / 86400000;
    if (!includeTime) days = Math.floor(days);
    return days;
  },
};
