import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { passedForPush, type Runner, verify } from "../../../tools/harness/check.ts";
import { verificationEnvironment } from "../../../tools/harness/git-env.ts";
import { handleStop } from "../../../tools/harness/stop-hook.ts";

const roots: string[] = [];
const repo = () => {
  const root = mkdtempSync(join(tmpdir(), "ptica-stop-"));
  roots.push(root);
  return root;
};
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});
function fake(fail?: string): Runner & { calls: string[] } {
  const calls: string[] = [];
  return Object.assign(
    (_root: string, script: string, log: string) => {
      calls.push(script);
      if (script === fail) writeFileSync(log, "検証失敗\n", { flag: "a" });
      return script !== fail;
    },
    { calls },
  );
}
/** A repository on a branch that left origin's default branch at its first commit. */
function gitRepo() {
  const root = repo();
  const git = (...args: string[]) => execFileSync("git", args, { cwd: root, encoding: "utf8", env: verificationEnvironment() }).trim();
  git("init", "-q");
  // As in this repository. Git refuses to add an ignored path by name, and a record must not change the tree that it describes.
  writeFileSync(join(root, ".gitignore"), ".harness/\n");
  writeFileSync(join(root, "a.ts"), "export {};\n");
  writeFileSync(join(root, "guide.md"), "# Guide\n");
  const commit = () => {
    git("add", ".");
    git("-c", "user.name=Example", "-c", "user.email=example@example.com", "commit", "-qm", "Change");
  };
  commit();
  git("update-ref", "refs/remotes/origin/HEAD", "HEAD");
  return { root, git, commit };
}
it("lints and checks types at Stop in a checkout without Git history", () => {
  const root = repo(),
    run = fake();
  expect(handleStop({}, { root, run })).toEqual({});
  expect(run.calls).toEqual(["lint", "typecheck:fast"]);
  expect(JSON.parse(readFileSync(join(root, ".harness/stop-timings.json"), "utf8")).steps[0].ok).toBe(true);
});
it("skips the Stop check until code changes, and again after it passed", () => {
  const { root, git } = gitRepo();
  const run = fake();
  const stop = () => handleStop({}, { root, run });
  stop();
  writeFileSync(join(root, "guide.md"), "# Changed\n");
  stop();
  expect(run.calls).toEqual([]);
  writeFileSync(join(root, "b.ts"), "export const b = 1;\n");
  const status = git("status", "--porcelain");
  stop();
  stop();
  expect(run.calls).toEqual(["exec", "typecheck:fast"]);
  // Finding the changes leaves the index alone.
  expect(git("status", "--porcelain")).toBe(status);
  // A deleted file has nothing to lint, but its importers need a type check.
  rmSync(join(root, "b.ts"));
  stop();
  expect(run.calls).toEqual(["exec", "typecheck:fast", "typecheck:fast"]);
});
it("checks code that was committed before the first Stop, and lints only the changed files", () => {
  const { root, commit } = gitRepo();
  writeFileSync(join(root, "b.ts"), "export const b = 1;\n");
  commit();
  const linted: string[][] = [];
  const run: Runner = (_root, script, _log, args) => {
    if (script === "exec") linted.push(args!);
    return true;
  };
  handleStop({}, { root, run });
  expect(linted).toEqual([["oxlint", "--type-aware", "--deny-warnings", "b.ts"]]);
});
it("checks again after a failure, and does not record an edit made during the check", () => {
  const { root } = gitRepo();
  writeFileSync(join(root, "b.ts"), "export const b = 1;\n");
  const failing = fake("typecheck:fast");
  expect(handleStop({}, { root, run: failing })).toMatchObject({ decision: "block" });
  const editing: Runner = () => {
    writeFileSync(join(root, "b.ts"), "export const b = 2;\n");
    return true;
  };
  expect(handleStop({}, { root, run: editing })).toEqual({});
  const run = fake();
  handleStop({}, { root, run });
  expect(run.calls).toEqual(["exec", "typecheck:fast"]);
});
it("does not block on another running check, and checks at the next Stop", () => {
  const { root } = gitRepo();
  writeFileSync(join(root, "b.ts"), "export const b = 1;\n");
  mkdirSync(join(root, ".harness/lock"), { recursive: true });
  writeFileSync(join(root, ".harness/lock/pid"), String(process.pid));
  expect(handleStop({}, { root, run: fake() })).toMatchObject({ systemMessage: expect.stringContaining("Another check is running") });
  rmSync(join(root, ".harness/lock"), { recursive: true });
  const run = fake();
  handleStop({}, { root, run });
  expect(run.calls).toEqual(["exec", "typecheck:fast"]);
});
it("asks for a repair after a failure, and checks again when stop_hook_active is set", () => {
  const root = repo(),
    run = fake("typecheck:fast");
  expect(handleStop({}, { root, run })).toMatchObject({ decision: "block", reason: expect.stringContaining("検証失敗") });
  expect(handleStop({ stop_hook_active: true }, { root, run: fake() })).toEqual({});
  expect(handleStop({ stop_hook_active: true }, { root, run })).toMatchObject({ systemMessage: expect.stringContaining("unverified") });
  expect(run.calls).toHaveLength(4);
});
it("needs no push check for content that passed the push or the full check", () => {
  const { root } = gitRepo();
  for (const mode of ["push", "full"] as const) {
    writeFileSync(join(root, "a.ts"), `export const mode = "${mode}";\n`);
    expect(passedForPush(root)).toBe(false);
    expect(verify(root, "stop", { run: fake() }).ok).toBe(true);
    expect(passedForPush(root)).toBe(false);
    expect(verify(root, mode, { run: fake() }).ok).toBe(true);
    expect(passedForPush(root)).toBe(true);
  }
});
it("runs lint, types and unit tests before a push", () => {
  const run = fake();
  expect(verify(repo(), "push", { run }).ok).toBe(true);
  expect(run.calls).toEqual(["lint", "typecheck:fast", "test:unit"]);
});
it("全件検証は環境を先に確認し、自動修正せず全テストを実行する", () => {
  const root = repo(),
    run = fake();
  expect(verify(root, "full", { run }).ok).toBe(true);
  expect(run.calls).toEqual(["doctor", "lint", "typecheck", "test", "check-licenses"]);
  const args: string[][] = [];
  verify(root, "full", {
    run: (_root, script, _log, options) => {
      if (script === "doctor") args.push(options ?? []);
      return true;
    },
  });
  expect(args).toEqual([["--integration", "--tools-only"]]);
  const broken = fake("doctor");
  expect(verify(root, "full", { run: broken }).ok).toBe(false);
  expect(broken.calls).toEqual(["doctor"]);
});
it("競合する検証と実行例外を成功にせず、例外後もロックを解放する", () => {
  const root = repo();
  const run: Runner = () => {
    expect(verify(root, "stop", { run: fake() })).toMatchObject({ ok: false, reason: expect.stringContaining("Another check is running") });
    throw new Error("起動失敗");
  };
  expect(() => verify(root, "stop", { run })).toThrow("起動失敗");
  expect(verify(root, "stop", { run: fake() }).ok).toBe(true);
});
it("CodexとClaudeのhook設定を揃える", () => {
  const read = (path: string) => JSON.parse(readFileSync(new URL(`../../../${path}`, import.meta.url), "utf8"));
  expect(read(".codex/hooks.json").hooks).toEqual(read(".claude/settings.json").hooks);
});
