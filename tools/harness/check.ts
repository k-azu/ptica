// Run the unit or full verification sequence and record its logs and step timings in .harness/.
// Run `pnpm check` for full verification. The agent Stop hook invokes unit mode.
// In GitHub Actions it also prints each step's output, so that a failed run shows the failures and their annotations.

import { closeSync, mkdirSync, mkdtempSync, openSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { slowTestAnnotations, slowTestSection } from "../slow-test-reporter.ts";
import { verificationEnvironment } from "./git-env.ts";
import { runInGroup } from "./process.ts";

export type Runner = (root: string, script: string, log: string, args?: string[], timeout?: number) => boolean;
export interface Verification {
  ok: boolean;
  reason?: string;
  /** Tests that used more than a fifth of their timeout in a passing full check. Read while the lock is held. */
  slowTests?: string;
}
export interface Step {
  script: string;
  ok: boolean;
  /** What the step wrote to the log. */
  output: string;
}
export function verify(root: string, mode: "unit" | "full", options: { run?: Runner; onStep?: (step: Step) => void } = {}): Verification {
  const dir = resolve(root, ".harness");
  mkdirSync(dir, { recursive: true });
  const release = lock(dir);
  if (!release) return { ok: false, reason: "Another check is running. Run the check again after it finishes." };
  const log = resolve(dir, `${mode}.log`);
  try {
    writeFileSync(log, "");
    const started = performance.now();
    const budget = mode === "unit" ? 120_000 : 14 * 60_000;
    const steps: { script: string; milliseconds: number; ok: boolean }[] = [];
    const commands: [string, string[]][] =
      mode === "unit"
        ? [["test:unit", []]]
        : [
            ["doctor", ["--integration", "--tools-only"]],
            ["lint", []],
            ["typecheck", []],
            ["test", []],
            ["check-licenses", []],
          ];
    for (const [script, args] of commands) {
      const start = performance.now();
      const remaining = Math.floor(budget - (start - started));
      if (!options.run) console.error(`Check: ${script}`);
      const offset = statSync(log).size;
      const ok = remaining > 0 && (options.run ?? runPnpm)(root, script, log, args, remaining);
      options.onStep?.({ script, ok, output: readFileSync(log).subarray(offset).toString("utf8") });
      steps.push({ script, milliseconds: Math.round(performance.now() - start), ok });
      writeFileSync(resolve(dir, `${mode}-timings.json`), `${JSON.stringify({ mode, steps }, null, 2)}\n`);
      if (!ok)
        return {
          ok: false,
          reason: `Check failed. See .harness/${mode}.log. Repair a missing environment instead of relaxing expectations or skip conditions.\n${tail(log)}`,
        };
    }
    const slowTests = mode === "full" ? slowTestSection(readFileSafe(log)) : "";
    return slowTests ? { ok: true, slowTests } : { ok: true };
  } finally {
    release();
  }
}

/** Keeps checks in one checkout from overlapping. Returns undefined while a live check holds the lock. */
function lock(dir: string): (() => void) | undefined {
  const path = resolve(dir, "lock");
  for (let attempt = 0; attempt < 2; attempt++) {
    // The lock appears with its pid already in it, so a check that stops at any point never leaves a lock without one.
    const staged = mkdtempSync(resolve(dir, "lock-"));
    writeFileSync(resolve(staged, "pid"), String(process.pid));
    try {
      renameSync(staged, path);
      return () => rmSync(path, { recursive: true, force: true });
    } catch (e) {
      rmSync(staged, { recursive: true, force: true });
      if (!["EEXIST", "ENOTEMPTY"].includes((e as NodeJS.ErrnoException).code ?? "")) throw e;
      if (isAlive(Number(readFileSafe(resolve(path, "pid"))))) return undefined;
      // Left by a check that ended, or by an older version that wrote the pid after it made the lock.
      rmSync(path, { recursive: true, force: true });
    }
  }
  return undefined;
}

function isAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (e) {
    return (e as NodeJS.ErrnoException).code !== "ESRCH";
  }
}

function readFileSafe(path: string): string {
  try {
    return readFileSync(path, "utf8");
  } catch {
    return "";
  }
}

export function runPnpm(root: string, script: string, log: string, args: string[] = [], timeout = 14 * 60_000): boolean {
  const fd = openSync(log, "a");
  try {
    writeFileSync(fd, `\n$ pnpm ${script} ${args.join(" ")}\n`);
    // The agent Stop hook starts this outside any pnpm script, so find pnpm on PATH instead of through npm_execpath.
    // Every descendant has stopped when this returns, before the caller releases the check lock.
    const run = runInGroup("pnpm", [script, ...args], { cwd: root, env: verificationEnvironment(), stdio: ["ignore", fd, fd], timeout });
    if (run.error) writeFileSync(fd, `${run.error.message}\n`);
    return run.ok;
  } finally {
    closeSync(fd);
  }
}
/** Prints a step's output in GitHub Actions, folding the output of a passing step. */
function printStep({ script, ok, output }: Step): void {
  process.stdout.write(ok ? `::group::pnpm ${script}\n${output.trim()}\n::endgroup::\n` : output);
}
function tail(log: string): string {
  return readFileSafe(log).trimEnd().split("\n").slice(-40).join("\n").slice(-4000);
}
if (import.meta.main) {
  const mode = process.argv[2];
  if (mode !== "unit" && mode !== "full") throw new Error("Specify unit or full as the check scope.");
  // In GitHub Actions, workflow commands on standard output become annotations and groups on the run.
  const github = process.env.GITHUB_ACTIONS === "true";
  const result = verify(process.cwd(), mode, github ? { onStep: printStep } : {});
  if (!result.ok) {
    console.error(result.reason);
    process.exitCode = 1;
  } else if (result.slowTests) {
    // Locally the test output is only in the log, so show the slow test list after a successful full check.
    if (github) for (const line of slowTestAnnotations(result.slowTests)) console.log(line);
    else console.error(result.slowTests);
  }
}
