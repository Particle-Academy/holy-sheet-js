import { describe, expect, it } from "vitest";
import { Agent, ReadLimitExceeded, zipSync } from "../src";
import { ReadLimits } from "../src/reader/read-limits";

function content(body = "spreadsheet"): string {
  return `<o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:x="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><o:body><o:${body}><t:table t:name="Data"><t:table-row><t:table-cell o:value-type="float" o:value="7"/></t:table-row></t:table></o:${body}></o:body></o:document-content>`;
}
function bytes(extra: Record<string, string> = {}, template = false, body = "spreadsheet"): Uint8Array {
  const entries = { mimetype: "application/vnd.oasis.opendocument.spreadsheet" + (template ? "-template" : ""), "content.xml": content(body), ...extra };
  return zipSync(Object.entries(entries).map(([name, text]) => ({ name, data: new TextEncoder().encode(text) })));
}

describe("ODS resource limits before tree construction", () => {
  it.each(["maxOdsElements", "maxOdsAttributes"])("refuses %s at its first excess", limit => {
    try {
      Agent.read(bytes(), { limits: { [limit]: 5 } });
      expect.fail("the sixth resource must be refused");
    } catch (error) {
      expect(error).toBeInstanceOf(ReadLimitExceeded);
      expect(error).toMatchObject({ limit, max: 5, actual: 6 });
    }
  });
  it("accepts an exact budget and an override", () => {
    expect(Agent.read(bytes(), { limits: { maxOdsElements: 6, maxOdsAttributes: 6 } }).sheets[0]!.cells.A1!.value).toBe(7);
  });
  it.each([
    ["maxOdsElements", { "meta.xml": "<m><p/></m>" }, 7],
    ["maxOdsAttributes", { "meta.xml": '<m a="1"/>' }, 6],
    ["maxOdsElements", { "styles.xml": "<s/>" }, 6],
  ] as const)("adds other parsed parts to %s", (limit, extra, maximum) => {
    expect(() => Agent.read(bytes(extra), { limits: { [limit]: maximum } })).toThrow(ReadLimitExceeded);
  });
  it("checks templates before their first family tree and counts content once", () => {
    expect(() => Agent.read(bytes({}, true, "text"), { limits: { maxOdsElements: 1 } })).toThrow(ReadLimitExceeded);
    expect(Agent.read(bytes({}, true), { limits: { maxOdsElements: 6, maxOdsAttributes: 6 } }).sourceKind).toBe("template");
  });
  it("keeps XLSX and its defaults unchanged", () => {
    const xlsx = Agent.toBytes({ sheets: [{ name: "Data", cells: { A1: 7 } }] });
    expect(Agent.read(xlsx, { limits: { maxOdsElements: 1, maxOdsAttributes: 1 } }).sheets).toHaveLength(1);
    expect(ReadLimits.from().max("maxElements")).toBe(8388608);
    expect(ReadLimits.from().max("maxOdsElements")).toBe(2500000);
    expect(ReadLimits.from().max("maxOdsAttributes")).toBe(4000000);
  });
});
