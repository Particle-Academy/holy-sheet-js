import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { Agent, ArchiveRefused, DEFAULT_READ_LIMITS, unzipSync, zipSync } from "../src";

/**
 * How many styles a workbook may define (`maxStyles`), counted before one is
 * built. The cases are in `styleLimits` of the PHP repo's
 * tests/fixtures/read-options/cases.json, which the ports of Holy Sheet share;
 * each says how many styles its parts hold, so each is refused one below that
 * and read at it.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;
type Pieces = Array<[string, number]>;

const DIR = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "read-options")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "read-options");
if (!existsSync(join(DIR, "cases.json"))) throw new Error(`read-option fixtures not found at ${DIR}`);
const shared: Any = JSON.parse(readFileSync(join(DIR, "cases.json"), "utf8")).styleLimits;

/** A shared file with other parts, each its pieces as often as said. */
function fileOf(name: string, parts: Record<string, Pieces>): Uint8Array {
  const entries = unzipSync(new Uint8Array(readFileSync(join(DIR, name))));
  for (const [part, pieces] of Object.entries(parts)) {
    expect(entries[part], part).toBeDefined();
    entries[part] = new TextEncoder().encode(pieces.map(([text, times]) => text.repeat(times)).join(""));
  }
  return zipSync(Object.entries(entries).map(([path, data]) => ({ name: path, data })));
}

/** An .xlsx with that many cell formats. */
const formats = (count: number): Uint8Array =>
  fileOf("every-part.xlsx", {
    "xl/styles.xml": [
      ['<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs>', 1],
      ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>', count],
      ["</cellXfs></styleSheet>", 1],
    ],
  });

/** What refused it, or "read". */
function answer(work: () => unknown): Any {
  try {
    work();
  } catch (e) {
    if (e instanceof ArchiveRefused) return [e.name, e.reason, e.limit, e.max, e.actual];
    throw e;
  }
  return "read";
}
const over = (max: number, actual: number): Any => ["ReadLimitExceeded", "read_limit", "maxStyles", max, actual];

describe("the styles of a workbook", () => {
  const most = DEFAULT_READ_LIMITS.maxStyles;

  for (const c of shared.cases) {
    it(`are counted over all its lists and parts: ${c.name}`, () => {
      const bytes = fileOf(c.file, c.parts);
      expect(answer(() => Agent.read(bytes, { limits: { maxStyles: c.styles - 1 } }))).toEqual(over(c.styles - 1, c.styles));
      expect(answer(() => Agent.read(bytes, { limits: { maxStyles: c.styles } }))).toBe("read");
    });
  }

  it("are refused in the words the ports share", () => {
    expect(() => Agent.read(formats(3), { limits: { maxStyles: 1 } })).toThrow(shared.message);
  });

  it("are refused past the default before one is built, and read at it", () => {
    const many = formats(5 * most);
    const start = performance.now();
    expect(answer(() => Agent.read(many))).toEqual(over(most, 5 * most));
    expect(performance.now() - start).toBeLessThan(5000);
    expect(answer(() => Agent.read(formats(most + 1)))).toEqual(over(most, most + 1));
    expect(answer(() => Agent.read(formats(most)))).toBe("read");
  }, 60_000);

  it("are counted for a file read from a path too", async () => {
    const dir = mkdtempSync(join(tmpdir(), "styles-"));
    try {
      const path = join(dir, "a.xlsx");
      writeFileSync(path, formats(most + 1));
      await expect(Agent.describe(path)).rejects.toMatchObject({ reason: "read_limit", limit: "maxStyles", max: most, actual: most + 1 });
      await expect(Agent.describe(path, { limits: { maxStyles: most + 1 } })).resolves.toBeDefined();
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  it("are counted when a template is converted, which parses the styles of an .ots", () => {
    for (const count of [most, most + 1]) {
      const parts = structuredClone(shared.template.parts);
      parts["content.xml"][1][1] = count;
      const bytes = fileOf(shared.template.file, parts);
      expect(answer(() => Agent.convertTemplate(bytes))).toEqual(count === most ? "read" : over(most, count));
    }
  }, 60_000);
});
