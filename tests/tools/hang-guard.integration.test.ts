import { spawnSync } from "node:child_process";
import { resolve } from "node:path";
import { expect, it } from "vitest";

const guard = resolve(import.meta.dirname, "../../tools/hang-guard.cjs");
const run = (args: string[]) =>
  spawnSync(process.execPath, args, {
    encoding: "utf8",
    env: { ...process.env, NODE_OPTIONS: `--require ${guard}`, HANG_GUARD_SECONDS: "0.2" },
    // Within the test timeout, so that a guard that never fires fails the test with a null status.
    timeout: 4_000,
  });

// The script lives outside any tools/ directory, like tests/visual/run.ts and apps/vscode/test/run.ts.
it("stops a verification script under tests/ that runs past its deadline with 124, and lists what keeps it alive", () => {
  const stopped = run([resolve(import.meta.dirname, "../fixtures/never-ends.ts")]);
  expect(stopped.status).toBe(124);
  expect(stopped.stderr).toContain("::error title=Check did not finish within 0.2 s::");
  expect(stopped.stderr).toMatch(/^Active resources: .*\bTimeout\b/m);
});

it("leaves alone a process that is not a TypeScript entry, such as pnpm or a development server", () => {
  expect(run(["-e", "setTimeout(() => {}, 500)"]).status).toBe(0);
});
