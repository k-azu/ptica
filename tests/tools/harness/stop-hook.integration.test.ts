import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { type Runner, verify } from "../../../tools/harness/check.ts";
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
it("Stopは単体テスト全件だけを毎回実行し、成功キャッシュを保存しない", () => {
  const root = repo(),
    run = fake();
  expect(handleStop({}, { root, run })).toEqual({});
  expect(handleStop({}, { root, run })).toEqual({});
  expect(run.calls).toEqual(["test:unit", "test:unit"]);
  expect(existsSync(join(root, ".harness/state.json"))).toBe(false);
  expect(JSON.parse(readFileSync(join(root, ".harness/unit-timings.json"), "utf8")).steps[0].ok).toBe(true);
});
it("失敗で修復を要求し、修復後はstop_hook_activeでも再実行する", () => {
  const root = repo(),
    run = fake("test:unit");
  expect(handleStop({}, { root, run })).toMatchObject({ decision: "block", reason: expect.stringContaining("検証失敗") });
  expect(handleStop({ stop_hook_active: true }, { root, run: fake() })).toEqual({});
  expect(handleStop({ stop_hook_active: true }, { root, run })).toMatchObject({ systemMessage: expect.stringContaining("unverified") });
  expect(run.calls).toHaveLength(2);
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
    expect(verify(root, "unit", { run: fake() })).toMatchObject({ ok: false, reason: expect.stringContaining("Another check is running") });
    throw new Error("起動失敗");
  };
  expect(() => verify(root, "unit", { run })).toThrow("起動失敗");
  expect(verify(root, "unit", { run: fake() }).ok).toBe(true);
});
it("CodexとClaudeのhook設定を揃える", () => {
  const read = (path: string) => JSON.parse(readFileSync(new URL(`../../../${path}`, import.meta.url), "utf8"));
  expect(read(".codex/hooks.json").hooks).toEqual(read(".claude/settings.json").hooks);
});
