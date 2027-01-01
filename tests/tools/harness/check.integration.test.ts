import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { afterEach, expect, it } from "vitest";
import { verify } from "../../../tools/harness/check.ts";

const check = resolve(import.meta.dirname, "../../../tools/harness/check.ts");
const roots: string[] = [];
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});

/** Runs `check.ts stop` in an empty checkout whose pnpm prints a failed assertion followed by 60 lines. */
function runCheck(env: Record<string, string>, exitCode: number) {
  const root = mkdtempSync(join(tmpdir(), "ptica-check-"));
  roots.push(root);
  mkdirSync(join(root, "bin"));
  writeFileSync(
    join(root, "bin/pnpm"),
    `#!/bin/sh\necho "FAIL sample.test.ts > adds numbers"\necho "AssertionError: expected 3 to be 4"\nseq 1 60\nexit ${exitCode}\n`,
    { mode: 0o755 },
  );
  const { GITHUB_ACTIONS: _, ...inherited } = process.env;
  const run = spawnSync(process.execPath, [check, "stop"], {
    cwd: root,
    encoding: "utf8",
    env: { ...inherited, PATH: `${join(root, "bin")}:${process.env.PATH}`, ...env },
  });
  return { ...run, log: readFileSync(join(root, ".harness/stop.log"), "utf8") };
}

it("prints a failed step's whole output on standard output in GitHub Actions", () => {
  const run = runCheck({ GITHUB_ACTIONS: "true" }, 1);
  expect(run.status).toBe(1);
  expect(run.stdout).toContain("FAIL sample.test.ts > adds numbers\nAssertionError: expected 3 to be 4\n1\n");
  expect(run.stdout).toContain("\n60\n");
  expect(run.stdout).not.toContain("::group::");
});

it("folds a passing step's output into a group in GitHub Actions", () => {
  const run = runCheck({ GITHUB_ACTIONS: "true" }, 0);
  expect(run.status).toBe(0);
  expect(run.stdout).toMatch(/^::group::pnpm lint\n.*AssertionError: expected 3 to be 4\n.*\n60\n::endgroup::\n$/s);
});

it("keeps step output in the log and shows only its tail elsewhere", () => {
  const run = runCheck({}, 1);
  expect(run.status).toBe(1);
  expect(run.stdout).toBe("");
  expect(run.stderr).toContain("\n60");
  expect(run.stderr).not.toContain("AssertionError");
  expect(run.log).toContain("AssertionError: expected 3 to be 4");
});

it("takes over a lock that names no live check, and keeps one that does", () => {
  const root = mkdtempSync(join(tmpdir(), "ptica-check-"));
  roots.push(root);
  const lock = join(root, ".harness/lock");
  const passing = { run: () => true };
  // A check that stopped between making the lock and writing its pid left the lock empty.
  mkdirSync(lock, { recursive: true });
  expect(verify(root, "stop", passing)).toEqual({ ok: true });
  mkdirSync(lock);
  writeFileSync(join(lock, "pid"), "");
  expect(verify(root, "stop", passing)).toEqual({ ok: true });
  mkdirSync(lock);
  writeFileSync(join(lock, "pid"), String(process.pid));
  expect(verify(root, "stop", passing)).toEqual({ ok: false, busy: true, reason: expect.stringMatching(/^Another check is running/) });
  // The check releases the lock it took and leaves no staged lock behind.
  rmSync(lock, { recursive: true });
  expect(verify(root, "stop", passing)).toEqual({ ok: true });
  expect(readdirSync(join(root, ".harness")).filter((name) => name.startsWith("lock"))).toEqual([]);
});
