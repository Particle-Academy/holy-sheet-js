import { expect, it } from "vitest";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { runPhp } from "./php-process";

it("passes oracle paths and arguments literally to the native PHP binary", () => {
  const dir = mkdtempSync(join(tmpdir(), "holy sheet oracle "));
  try {
    const script = join(dir, "ordinary input.php");
    writeFileSync(script, "<?php echo json_encode(array_slice($argv, 1), JSON_THROW_ON_ERROR);");
    const values = ["space in a value", "ampersand & value", "$(literal)", 'a"b', "a'b"];
    expect(JSON.parse(runPhp([script, ...values]).toString("utf8"))).toEqual(values);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
