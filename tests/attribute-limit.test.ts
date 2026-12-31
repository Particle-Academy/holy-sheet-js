import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { join } from "node:path";
import { Agent, ArchiveRefused, UnsupportedFormatException, unzipSync, zipSync } from "../src";
import { parseXml } from "../src/reader/xml";
import { checkTags } from "../src/zip/tag-limit";

/**
 * How many attributes one XML element of a file may have, and how much work its namespaces
 * may be. The cases are in
 * tests/fixtures/attribute-limit-cases.json, one file for the PHP, Node and Python
 * engines of Last Word, Dark Slide and Holy Sheet. What a whole file is held to is in `tagLimits`
 * of the PHP repo's tests/fixtures/read-options/cases.json, which the ports of Holy Sheet share.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const fixture: Any = JSON.parse(readFileSync(new URL("./fixtures/attribute-limit-cases.json", import.meta.url), "utf8"));
const encoder = new TextEncoder();
const decoder = new TextDecoder();

function part(c: Any, count: number): Uint8Array {
  const attributes = Array.from({ length: count }, (_, i) => c.attribute.replaceAll("#", String(i + 1))).join("");
  const xml: string = c.before + (c.open + attributes + c.close).repeat(c.elements) + c.after;
  if (c.encoding === "utf-8") return encoder.encode(xml);
  if (c.encoding === "latin-1") return new Uint8Array(Buffer.from(xml, "latin1"));
  const bytes = Buffer.from("\uFEFF" + xml, "utf16le");
  return new Uint8Array(c.encoding === "utf-16be" ? bytes.swap16() : bytes);
}

function answer(work: () => unknown): Any {
  try {
    work();
  } catch (e) {
    if (e instanceof ArchiveRefused) return [e.reason, e.limit, e.max, e.actual];
    if (e instanceof UnsupportedFormatException) return "encoding";
    throw e;
  }
  return "ok";
}

const over = ["read_limit", "maxAttributes", 256, 257];
const answers: Any = { ok: "ok", limit: over, encoding: "encoding" };

describe("the attributes of one element", () => {
  for (const c of fixture.cases) {
    it(`are counted as they are written: ${c.name}`, () => {
      expect(answer(() => checkTags(part(c, 256), 256, Infinity))).toEqual(answers[c.at256]);
      expect(answer(() => checkTags(part(c, 257), 256, Infinity))).toEqual(answers[c.at257]);
      if (c.at257 === "limit") expect(answer(() => checkTags(part(c, 257), 257, Infinity))).toBe("ok");
    });
  }

  it("say which limit, its value and what the file needs", () => {
    expect(() => checkTags(encoder.encode(`<a${' a="1"'.repeat(1500)}/>`), 1000, Infinity)).toThrow(
      "Spreadsheet refused: one XML element has 1,500 attributes, over the limit of 1,000 attributes (maxAttributes) by 500.",
    );
  });

  const long: Record<string, () => string> = {
    attributes: () => `<a${' a="1"'.repeat(1000000)}/>`,
    "tags in a comment": () => `<r><!--${`<a${' a="1"'.repeat(300)}/>`.repeat(3000)}--></r>`,
    "tags in CDATA sections": () => `<r>${`<![CDATA[<a${' a="1"'.repeat(300)}/>]]>`.repeat(3000)}</r>`,
    blanks: () => `<a${" ".repeat(5000000)}/>`,
    "a name": () => `<a ${"a".repeat(5000000)}/>`,
    "an open quote": () => `<a${' a="1"'.repeat(200)} a="${" ".repeat(5000000)}`,
    signs: () => "<".repeat(5000000),
  };
  for (const [name, xml] of Object.entries(long)) {
    it(`are counted in the time the part's length takes: ${name}`, () => {
      const bytes = encoder.encode(xml());
      const start = performance.now();
      answer(() => checkTags(bytes, 256, Infinity));
      expect(performance.now() - start).toBeLessThan(3000);
    });
  }
});

function pieces(list: [text: string, times: number][], encoding = "utf-8"): Uint8Array {
  const xml = list.map(([text, times]) => (text.includes("#") ? Array.from({ length: times }, (_, i) => text.replaceAll("#", String(i + 1))).join("") : text.repeat(times))).join("");
  return encoding === "utf-8" ? encoder.encode(xml) : new Uint8Array(Buffer.from("\uFEFF" + xml, "utf16le"));
}

describe("the namespace declarations in scope", () => {
  for (const c of fixture.namespaces) {
    it(`are added up: ${c.name}`, () => {
      const data = pieces(c.pieces, c.encoding);
      expect(checkTags(data, 256, c.lookups)).toBe(c.lookups);
      expect(checkTags(data, 256, c.lookups + 5, 5)).toBe(c.lookups + 5);
      expect(answer(() => checkTags(data, 256, c.lookups - 1))).toEqual(["read_limit", "maxNamespaceLookups", c.lookups - 1, c.lookups]);
    });
  }
});

const DIR = process.env.HOLY_SHEET_PHP_SRC
  ? join(process.env.HOLY_SHEET_PHP_SRC, "..", "tests", "fixtures", "read-options")
  : join(__dirname, "..", "..", "holy-sheet", "tests", "fixtures", "read-options");
const shared: Any = JSON.parse(readFileSync(join(DIR, "cases.json"), "utf8")).tagLimits;
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(join(DIR, name)));

/** The file with other bytes for one part. */
function replaced(name: string, part: string, change: (xml: Uint8Array) => Uint8Array): Uint8Array {
  const entries = unzipSync(file(name));
  expect(entries[part], part).toBeDefined();
  return zipSync(Object.entries(entries).map(([path, data]) => ({ name: path, data: path === part ? change(data) : data })));
}

/** The file with `count` attributes on the first element of one part, its own included. */
function widen(name: string, part: string, count: number): Uint8Array {
  return replaced(name, part, (data) => {
    const xml = decoder.decode(data);
    const tag = /<[A-Za-z][^>]*?(?=\/?>)/.exec(xml)!;
    const at = tag.index + tag[0].length;
    const more = Array.from({ length: count - (tag[0].split("=").length - 1) }, (_, i) => ` more${i}="1"`).join("");
    return encoder.encode(xml.slice(0, at) + more + xml.slice(at));
  });
}

describe("a file", () => {
  const hostile = pieces(fixture.hostile.pieces);

  for (const [name, parts] of Object.entries<string[]>(shared.parts)) {
    for (const part of parts) {
      it(`is held to both limits in every part, and read past them when told: ${name} ${part}`, () => {
        const past = widen(name, part, 257);
        expect(Agent.read(widen(name, part, 256))).toEqual(Agent.read(file(name)));
        expect(answer(() => Agent.read(past))).toEqual(over);
        expect(Agent.read(past, { limits: { maxAttributes: 257 } })).toEqual(Agent.read(file(name)));
        expect(answer(() => Agent.read(replaced(name, part, () => hostile))).slice(0, 3)).toEqual(["read_limit", "maxNamespaceLookups", 268435456]);
      });
    }
  }

  for (const [name, part] of shared.converted) {
    it(`is held to both limits when converted: ${name} ${part}`, () => {
      expect(answer(() => Agent.convertTemplate(widen(name, part, 257)))).toEqual(over);
      expect(answer(() => Agent.convertTemplate(widen(name, part, 256)))).toBe("ok");
      expect(answer(() => Agent.convertTemplate(replaced(name, part, () => hostile)))[1]).toBe("maxNamespaceLookups");
    });
  }

  for (const c of shared.hidden) {
    it(`is refused for a wide element whatever is before it: ${c.name}`, () => {
      const bytes = replaced("every-part.xlsx", "xl/worksheets/sheet1.xml", () => pieces(c.pieces, c.encoding));
      expect(answer(() => Agent.read(bytes))).toEqual(c.refused === "encoding" ? "encoding" : ["read_limit", "maxAttributes", 256, 300]);
    });
  }

  it("is refused for a part in an encoding that cannot be counted", () => {
    const bytes = replaced("every-part.xlsx", "xl/styles.xml", () => encoder.encode(`<?xml version="1.0" encoding="UTF-7"?><r>${" ".repeat(2000)}</r>`));
    expect(() => Agent.read(bytes)).toThrow("one of its XML parts is in an encoding that spreadsheet files do not use");
  });
});

it("ends a comment that begins <!--> where the PHP package's parser does", () => {
  expect(() => parseXml('<!--><r a="--><!DOCTYPE r><r/>')).toThrow(UnsupportedFormatException);
  expect(parseXml("<!--><!DOCTYPE r> --><r/>")?.name).toBe("r");
});
