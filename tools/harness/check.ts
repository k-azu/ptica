// Run the unit or full verification sequence and record its logs and step timings in .harness/.
// Run `pnpm check` for full verification. The agent Stop hook invokes unit mode.
// In GitHub Actions it also prints each step's output, so that a failed run shows the failures and their annotations.

import { type SpawnSyncOptions, spawnSync } from "node:child_process";
import { closeSync, mkdirSync, openSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { slowTestAnnotations, slowTestSection } from "../slow-test-reporter.ts";
import { verificationEnvironment } from "./git-env.ts";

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

/** 同じチェックアウトで検証が重ならないようにする。取れなければ undefined。 */
function lock(dir: string): (() => void) | undefined {
  const path = resolve(dir, "lock");
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      mkdirSync(path);
      writeFileSync(resolve(path, "pid"), String(process.pid));
      return () => rmSync(path, { recursive: true, force: true });
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== "EEXIST") throw e;
      if (isAlive(Number(readFileSafe(resolve(path, "pid"))))) return undefined;
      rmSync(path, { recursive: true, force: true }); // 終了したプロセスが残したロック
    }
  }
  return undefined;
}

function isAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return true; // 書き込み途中の可能性があるので、生きているとみなす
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
    // Nodeの同期版もdetachedを扱うが、SpawnSyncOptionsには宣言がない。
    const options: SpawnSyncOptions & { detached: boolean } = {
      cwd: root,
      // pnpmの子・孫も同じグループに置き、終了処理をこの検証だけに限定する。
      detached: true,
      env: verificationEnvironment(),
      stdio: ["ignore", fd, fd],
      timeout,
      killSignal: "SIGKILL",
    };
    const run = spawnSync("pnpm", [script, ...args], options);
    // タイムアウトでpnpmだけが終了しても、子孫は残り得る。
    // 正常終了・失敗時の残留も止めてから、呼び出し元が検証ロックを解放する。
    if (run.pid) {
      try {
        process.kill(-run.pid, "SIGKILL");
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "ESRCH") throw error;
      }
    }
    if (run.error) writeFileSync(fd, `${run.error.message}\n`);
    return run.status === 0 && !run.error;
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
