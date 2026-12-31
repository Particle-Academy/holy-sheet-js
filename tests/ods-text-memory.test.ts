import { expect, it } from "vitest";
import { buildSync } from "esbuild";
import { mkdtempSync, writeFileSync, unlinkSync, rmdirSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { paragraph } from "../src/reader/ods/ods-text";
import { parseXml } from "../src/reader/xml";

it("does not retain one rope node for every character of ODS text", () => {
  const bundled = buildSync({ entryPoints: [resolve("src/reader/ods/ods-text.ts")], bundle: true, platform: "node", format: "cjs", write: false });
  const folder = mkdtempSync(join(tmpdir(), "ods-text-memory-"));
  const script = join(folder, "check.cjs");
  try {
    writeFileSync(script, bundled.outputFiles[0]!.text + `
const assert = require("node:assert/strict");
const input = "x".repeat(1048576);
const p = { name: "p", attrs: {}, children: [], text: input, content: [input] };
global.gc();
const before = process.memoryUsage().heapUsed;
const output = module.exports.paragraph(p);
const retained = process.memoryUsage().heapUsed - before;
console.log(JSON.stringify({ retained, length: output.length }));
assert.ok(retained < 8 * 1048576, "ODS text retained " + retained + " heap bytes");
assert.equal(output, input);
`);
    const done = spawnSync(process.execPath, ["--expose-gc", "--max-old-space-size=256", script], { encoding: "utf8", timeout: 20000, maxBuffer: 65536 });
    expect(done.status, done.stderr.slice(-2000)).toBe(0);
    expect(JSON.parse(done.stdout).length).toBe(1048576);
  } finally {
    unlinkSync(script);
    rmdirSync(folder);
  }
}, 30000);

for (const [name, body, expected] of [
  ["mixed spans", "  alpha  <text:span>\nbeta </text:span>\t", "alpha beta "],
  ["explicit spaces", 'x<text:s text:c="2"/> \ty', "x   y"],
  ["non ASCII whitespace", "\u00a0 \tX\u00a0", "\u00a0 X\u00a0"],
  ["chunk boundary", "x".repeat(65535) + "🦊 \r\n y", "x".repeat(65535) + "🦊 y"],
  ["only whitespace", " \t\r\n".repeat(20000), ""],
] as const) it(`preserves ODF text: ${name}`, () => {
  const node = parseXml('<text:p xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">' + body + "</text:p>", { namespaces: true });
  expect(paragraph(node!)).toBe(expected);
});
