import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { Agent, ArchiveRefused, DEFAULT_READ_LIMITS, unzipSync, zipSync } from "../src";

/**
 * How many XML elements a workbook may have besides its cells, strings and
 * styles (`maxStructureElements`), counted before the part that holds them is
 * built. The cases are in `structureLimits` of the PHP repo's
 * tests/fixtures/read-options/cases.json, which the ports of Holy Sheet share;
 * each says how many its file has, so each is refused one below that and read at it.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;
type Pieces = Array<[string, number]>;

const DIR = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "read-options")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "read-options");
if (!existsSync(join(DIR, "cases.json"))) throw new Error(`read-option fixtures not found at ${DIR}`);
const shared: Any = JSON.parse(readFileSync(join(DIR, "cases.json"), "utf8")).structureLimits;

/** A shared file with other parts, each its pieces as often as said; a part it does not have is added. */
function fileOf(name: string, parts: Record<string, Pieces>): Uint8Array {
  const entries = unzipSync(new Uint8Array(readFileSync(join(DIR, name))));
  for (const [part, pieces] of Object.entries(parts)) {
    entries[part] = new TextEncoder().encode(pieces.map(([text, times]) => text.repeat(times)).join(""));
  }
  return zipSync(Object.entries(entries).map(([path, data]) => ({ name: path, data })));
}

/** A shared file whose second piece makes that many such elements in all. */
function fileWith(which: "names" | "template", elements: number): Uint8Array {
  const { file, parts, besides } = structuredClone(shared[which]);
  (Object.values(parts)[0] as Pieces)[1]![1] = elements - besides;
  return fileOf(file, parts);
}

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
const over = (max: number): Any => ["ReadLimitExceeded", "read_limit", "maxStructureElements", max, max + 1];

describe("what a workbook has besides cells, strings and styles", () => {
  const most = DEFAULT_READ_LIMITS.maxStructureElements;

  for (const c of shared.cases) {
    it(`counts: ${c.name}`, () => {
      const bytes = fileOf(c.file, c.parts);
      expect(answer(() => Agent.read(bytes, { limits: { maxStructureElements: c.elements - 1 } }))).toEqual(over(c.elements - 1));
      expect(answer(() => Agent.read(bytes, { limits: { maxStructureElements: c.elements } }))).toBe("read");
    });
  }

  it("says so in the words the ports share", () => {
    expect(() => Agent.read(fileWith("names", 100), { limits: { maxStructureElements: 1 } })).toThrow(shared.message);
  });

  it("refuses more than the default before it builds one, and reads that many", () => {
    const many = fileWith("names", 3 * most);
    const start = performance.now();
    expect(answer(() => Agent.read(many))).toEqual(over(most));
    expect(performance.now() - start).toBeLessThan(5000);
    expect(answer(() => Agent.read(fileWith("names", most + 1)))).toEqual(over(most));
    expect(answer(() => Agent.read(fileWith("names", most)))).toBe("read");
  }, 60_000);

  it("holds a file read from a path to it", async () => {
    const dir = mkdtempSync(join(tmpdir(), "structure-"));
    const path = join(dir, "a.xlsx");
    try {
      writeFileSync(path, fileWith("names", most + 1));
      await expect(Agent.describe(path)).rejects.toMatchObject({ limit: "maxStructureElements", actual: most + 1 });
      await expect(Agent.describe(path, { limits: { maxStructureElements: most + 1 } })).resolves.toHaveProperty("sheets");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }, 60_000);

  it("holds a template conversion to it, which parses the content of an .ots", () => {
    expect(answer(() => Agent.convertTemplate(fileWith("template", most)))).toBe("read");
    expect(answer(() => Agent.convertTemplate(fileWith("template", most + 1)))).toEqual(over(most));
  }, 60_000);

  it("reads a large workbook that has all of it as it did", () => {
    // 50 sheets, 5,000 comments, 10,000 hyperlinks and 20 charts of 5,000 points,
    // each with its values and its labels kept as Excel keeps them: 463,000 elements.
    const M = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
    const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
    const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
    const type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const range = (n: number): number[] => Array.from({ length: n }, (_, i) => i + 1);
    const rel = (id: string, of: string, to: string, more = ""): string => `<Relationship Id="${id}" Type="${type}${of}" Target="${to}"${more}/>`;
    const rels = (all: string): Pieces => [[`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all}</Relationships>`, 1]];
    const points = range(5000).map((i) => `<c:pt idx="${i - 1}"><c:v>${i}</c:v></c:pt>`).join("");
    const chart = `<c:chartSpace ${C}><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>`
      + `<c:cat><c:strRef><c:f>S1!$A$1:$A$5000</c:f><c:strCache><c:ptCount val="5000"/>${points}</c:strCache></c:strRef></c:cat>`
      + `<c:val><c:numRef><c:f>S1!$B$1:$B$5000</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="5000"/>${points}</c:numCache></c:numRef></c:val>`
      + "</c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>";
    const drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor>'
      + "<xdr:from><xdr:col>3</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:row>17</xdr:row></xdr:to>"
      + `<c:chart ${C} ${R} r:id="k"/></xdr:twoCellAnchor></xdr:wsDr>`;
    const comment = (i: number): string => `<comment ref="A${i}" authorId="0"><text><r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t>Note ${i}</t></r></text></comment>`;
    const parts: Record<string, Pieces> = {
      "xl/workbook.xml": [[`<workbook ${M} ${R}><sheets>${range(50).map((n) => `<sheet name="S${n}" sheetId="${n}" r:id="s${n}"/>`).join("")}</sheets></workbook>`, 1]],
      "xl/_rels/workbook.xml.rels": rels(range(50).map((n) => rel(`s${n}`, "worksheet", `worksheets/big${n}.xml`)).join("")),
    };
    for (const n of range(50)) {
      const rows = range(200).map((i) => `<row r="${i}"><c r="A${i}"><v>${i}</v></c></row>`).join("");
      const links = range(200).map((i) => `<hyperlink ref="A${i}" r:id="l${i}"/>`).join("");
      parts[`xl/worksheets/big${n}.xml`] = [[`<worksheet ${M} ${R}><sheetData>${rows}</sheetData><hyperlinks>${links}</hyperlinks></worksheet>`, 1]];
      parts[`xl/worksheets/_rels/big${n}.xml.rels`] = rels(
        rel("c", "comments", `../bigComments${n}.xml`) + (n <= 20 ? rel("d", "drawing", `../drawings/big${n}.xml`) : "")
        + range(200).map((i) => rel(`l${i}`, "hyperlink", `https://example.com/${i}`, ' TargetMode="External"')).join(""),
      );
      parts[`xl/bigComments${n}.xml`] = [[`<comments ${M}><authors><author>Ann</author></authors><commentList>${range(100).map(comment).join("")}</commentList></comments>`, 1]];
      if (n > 20) continue;
      parts[`xl/drawings/big${n}.xml`] = [[drawing, 1]];
      parts[`xl/drawings/_rels/big${n}.xml.rels`] = rels(rel("k", "chart", `../charts/big${n}.xml`));
      parts[`xl/charts/big${n}.xml`] = [[chart, 1]];
    }

    const bytes = fileOf("every-part.xlsx", parts);
    const sheets = (Agent.read(bytes) as Any).sheets;
    const count = (of: (sheet: Any) => number): number => sheets.reduce((sum: number, sheet: Any) => sum + of(sheet), 0);
    expect(sheets.map((s: Any) => s.name)).toEqual(range(50).map((n) => `S${n}`));
    expect(count((s) => Object.keys(s.cells).length)).toBe(10000);
    expect(count((s) => Object.values(s.cells).filter((c: Any) => c.comment !== undefined).length)).toBe(5000);
    expect(count((s) => s.charts?.length ?? 0)).toBe(20);
    // It is a big part of the default, so that a lower one would refuse it.
    expect(answer(() => Agent.read(bytes, { limits: { maxStructureElements: 460000 } }))).toEqual(over(460000));
  }, 60_000);
});
