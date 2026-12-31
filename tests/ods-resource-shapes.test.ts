import { expect, it } from "vitest";
import { OdsBudget } from "../src/zip/ods-budget";
import shapes from "./fixtures/reader-ods-shapes.json";

const limits = { maxOdsElements: 10000000, maxOdsAttributes: 10000000 };
it("keeps all 32 supplied malformed shapes", () => expect(Object.keys(shapes)).toHaveLength(32));
for (const [name, [unit, prefix]] of Object.entries(shapes)) for (const encoding of ["utf8", "utf16le", "utf16be"] as const) {
  it(`scans ${name} ${encoding} linearly`, () => {
    const elapsed = (size: number): number => {
      const text = "<w:document>" + prefix + unit.repeat(size);
      let data = Buffer.from(text, encoding === "utf8" ? "utf8" : "utf16le");
      if (encoding === "utf16be") data.swap16();
      if (encoding !== "utf8") data = Buffer.concat([Buffer.from(encoding === "utf16le" ? [255, 254] : [254, 255]), data]);
      const samples: number[] = [];
      for (let i = 0; i < 2; i++) {
        const budget = new OdsBudget(limits);
        const start = process.cpuUsage();
        budget.check(data, "part.xml");
        const used = process.cpuUsage(start);
        samples.push((used.user + used.system) / 1000000);
      }
      return Math.min(...samples);
    };
    const small = elapsed(5000), large = elapsed(20000);
    expect(large).toBeLessThan(Math.max(0.15, small * 8));
  });
}

it("counts an element following broken closing tags", () => {
  const budget = new OdsBudget({ ...limits, maxOdsElements: 1 });
  expect(() => budget.check(new TextEncoder().encode("<root>" + "</a".repeat(21) + "<p/>"), "part.xml")).toThrow("maxOdsElements");
});
it("counts only markup and complete attributes, deduplicating one parsed part", () => {
  const budget = new OdsBudget({ maxOdsElements: 2, maxOdsAttributes: 1 });
  const xml = new TextEncoder().encode('<r><!-- <a b="2"/> --><![CDATA[<a b="2"/>]]><a b="x=y"/></r>');
  budget.check(xml, "content.xml");
  budget.check(xml, "content.xml");
  expect(() => budget.check(new TextEncoder().encode("<a/>"), "meta.xml")).toThrow("maxOdsElements");
});
it("counts attributes in declarations and after malformed markup across parts", () => {
  const budget = new OdsBudget({ maxOdsElements: 100, maxOdsAttributes: 2 });
  budget.check(new TextEncoder().encode('<r xmlns="urn:test"/>'), "content.xml");
  expect(() => budget.check(new TextEncoder().encode('<r a="1" bad b="2"/>'), "meta.xml")).toThrow("maxOdsAttributes");
});
