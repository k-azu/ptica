// Run one of the verification sequences and record its logs, step timings and the verified tree in .harness/.
// Run `pnpm check` for full verification. The pre-push hook runs `pnpm check:push`, and the agent Stop hook invokes stop mode.
// In GitHub Actions it also prints each step's output, so that a failed run shows the failures and their annotations.

import { closeSync, mkdirSync, mkdtempSync, openSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { slowTestAnnotations, slowTestSection } from "../slow-test-reporter.ts";
import { verificationEnvironment } from "./git-env.ts";
import { runInGroup } from "./process.ts";
import { type Mode, recordVerified, verifiedTree, workingTree } from "./working-tree.ts";

export type Runner = (root: string, script: string, log: string, args?: string[], timeout?: number) => boolean;
export interface Verification {
  ok: boolean;
  reason?: string;
  /** Another check holds the lock, so this one did not run. */
  busy?: boolean;
  /** Tests that used more than a fifth of their timeout in a passing full check. Read while the lock is held. */
  slowTests?: string;
}
export interface Step {
  script: string;
  ok: boolean;
  /** What the step wrote to the log. */
  output: string;
}
type Command = [script: string, args: string[]];
/** The steps of each mode. docs/verification.md explains why each one runs where it does. */
function commandsFor(mode: Mode, files: string[] | undefined): Command[] {
  const lint: Command = files ? ["exec", ["oxlint", "--type-aware", "--deny-warnings", ...files]] : ["lint", []];
  if (mode === "stop") return files?.length === 0 ? [["typecheck:fast", []]] : [lint, ["typecheck:fast", []]];
  if (mode === "push")
    return [
      ["lint", []],
      ["typecheck:fast", []],
      ["test:unit", []],
    ];
  return [
    ["doctor", ["--integration", "--tools-only"]],
    ["lint", []],
    ["typecheck", []],
    ["test", []],
    ["check-licenses", []],
  ];
}

export interface VerifyOptions {
  run?: Runner;
  onStep?: (step: Step) => void;
  /** The files that stop mode lints. Without them it lints the whole repository. */
  files?: string[] | undefined;
}
export function verify(root: string, mode: Mode, options: VerifyOptions = {}): Verification {
  const dir = resolve(root, ".harness");
  mkdirSync(dir, { recursive: true });
  const release = lock(dir);
  if (!release) return { ok: false, busy: true, reason: "Another check is running. Run the check again after it finishes." };
  const log = resolve(dir, `${mode}.log`);
  try {
    writeFileSync(log, "");
    const tree = workingTree(root);
    const started = performance.now();
    const budget = mode === "stop" ? 120_000 : 14 * 60_000;
    const steps: { script: string; milliseconds: number; ok: boolean }[] = [];
    const commands = commandsFor(mode, options.files);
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
    // An edit made during the check is unverified, so record only a tree that stayed the same.
    if (tree && workingTree(root) === tree) recordVerified(root, mode, tree);
    const slowTests = mode === "full" ? slowTestSection(readFileSafe(log)) : "";
    return slowTests ? { ok: true, slowTests } : { ok: true };
  } finally {
    release();
  }
}

/** Whether this content passed the push check, or the full check that covers it. `pnpm check` itself always runs. */
export function passedForPush(root: string): boolean {
  const tree = workingTree(root);
  return tree !== undefined && (["push", "full"] as const).some((mode) => verifiedTree(root, mode) === tree);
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
  if (mode !== "stop" && mode !== "push" && mode !== "full") throw new Error("Specify stop, push or full as the check scope.");
  // In GitHub Actions, workflow commands on standard output become annotations and groups on the run.
  const github = process.env.GITHUB_ACTIONS === "true";
  const verified = mode === "push" && passedForPush(process.cwd());
  if (verified) console.error("Check: this content already passed.");
  const result: Verification = verified ? { ok: true } : verify(process.cwd(), mode, github ? { onStep: printStep } : {});
  if (!result.ok) {
    console.error(result.reason);
    process.exitCode = 1;
  } else if (result.slowTests) {
    // Locally the test output is only in the log, so show the slow test list after a successful full check.
    if (github) for (const line of slowTestAnnotations(result.slowTests)) console.log(line);
    else console.error(result.slowTests);
  }
}
