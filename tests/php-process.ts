import { execFileSync, execSync, type ExecFileSyncOptions } from "node:child_process";

let binary: string | undefined;

/** Resolve PHP through PATH shims once; pass oracle arguments to its real binary. */
export function runPhp(args: string[], options: ExecFileSyncOptions = {}): Buffer {
  binary ??= execSync('php -r "echo PHP_BINARY;"', { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim();
  return execFileSync(binary, args, options) as Buffer;
}
