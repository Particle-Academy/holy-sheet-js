import { describe, it, expect } from "vitest";
import { readAddress } from "../src/reader/read-limits";
import { phpTrim } from "../src/util";
import { phpTrim as odsTrim } from "../src/reader/ods/ns";
import { phpTrim as opsTrim } from "../src/ops/php";
import { Inference } from "../src";

/**
 * Text from a file or from an app must not take time that grows with the square
 * of its length. At this length the patterns these replaced took over a minute;
 * a pass over the text takes about a millisecond.
 */
const LONG = 250_000;

function within(limitMs: number, work: () => void): void {
  const start = performance.now();
  work();
  expect(performance.now() - start).toBeLessThan(limitMs);
}

describe("work that grows with the text, not with its square", () => {
  it("reads an address with a long run of spaces inside", () => {
    within(2000, () => expect(readAddress("A" + " ".repeat(LONG) + "1")).toBeNull());
  });

  it.each([["util", phpTrim], ["ods", odsTrim], ["ops", opsTrim]])("trims a long run of spaces inside (%s)", (_, trim) => {
    const text = "a" + " ".repeat(LONG) + "b";
    within(2000, () => expect(trim(" " + text + "\n")).toBe(text));
  });

  it("counts the decimals of a column with a long run of zeros", () => {
    const value = "1." + "0".repeat(LONG) + "1";
    within(2000, () => expect(Inference.detect([value], "price", {})).toMatchObject({ type: "currency" }));
  });
});

describe("phpTrim keeps PHP's set", () => {
  it.each([
    ["", ""],
    [" \t\n\r\0\x0B", ""],
    [" a b ", "a b"],
    ["\f a \f", "\f a \f"],
    ["\u00A0a\u00A0", "\u00A0a\u00A0"],
    ["\u2003a", "\u2003a"],
    ["a", "a"],
  ])("%j", (input, output) => {
    expect(phpTrim(input)).toBe(output);
  });
});
