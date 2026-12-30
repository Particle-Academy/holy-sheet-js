/**
 * Excel serial → ISO-8601 string. Mirrors PHP `Reader\Format\DateInverter`.
 *
 * A workbook that declares `<workbookPr date1904="1"/>` counts from 1904-01-01
 * instead (the old Mac default), so the same serial is 1462 days later;
 * `date1904` selects that epoch.
 */
export const DateInverter = {
  /**
   * What `read()` returns for a date cell's serial: `YYYY-MM-DD`, with the time
   * of day when `includeTime` asks for it or the value has one. The format of the
   * cell says how it is SHOWN; a time it does not show is still part of the
   * value. Null when no four-digit year holds it: that number is not a date.
   */
  valueOf(serial: number, includeTime = false, date1904 = false): string | null {
    const seconds = Math.round(serial * 86400);
    const unix = seconds + (date1904 ? -2082844800 : -2209161600);
    // 1000-01-01T00:00:00Z to 9999-12-31T23:59:59Z.
    if (!(unix >= -30610224000 && unix <= 253402300799)) return null;
    return DateInverter.toIso(serial, includeTime || seconds % 86400 !== 0, date1904);
  },

  toIso(serial: number, includeTime = false, date1904 = false): string {
    const epoch = date1904 ? Date.UTC(1904, 0, 1, 0, 0, 0) : Date.UTC(1899, 11, 30, 0, 0, 0);
    const ms = epoch + Math.round(serial * 86400) * 1000;
    const d = new Date(ms);
    const pad = (n: number) => String(n).padStart(2, "0");
    const date = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
    if (!includeTime) return date;
    return `${date}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}Z`;
  },
};
