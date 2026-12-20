import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { verificationEnvironment } from "../../../tools/harness/git-env.ts";
import { installHooks } from "../../../tools/harness/install-hooks.ts";
import { prePush, pushTarget } from "../../../tools/harness/pre-push.ts";

// Creates Git repositories and worktrees with child processes.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const roots: string[] = [];
function repo() {
  const root = mkdtempSync(join(tmpdir(), "ptica-push-"));
  roots.push(root);
  const git = (...args: string[]) => execFileSync("git", args, { cwd: root, encoding: "utf8", env: verificationEnvironment() }).trim();
  git("init", "-q");
  writeFileSync(join(root, "a.ts"), "export {};\n");
  git("add", ".");
  git("-c", "user.name=Example", "-c", "user.email=example@example.com", "commit", "-qm", "初期状態");
  const head = git("rev-parse", "HEAD");
  return { root, git, head, input: `refs/heads/main ${head} refs/heads/main ${"0".repeat(40)}\n` };
}
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});
it("HEAD以外・複数ref・削除・タグを検証済みとしてpushしない", () => {
  const { head, input } = repo();
  expect(pushTarget(input, head)).toBe(true);
  expect(pushTarget("", head)).toBe(false);
  for (const [value, message] of [
    [input + input, "Push only the current HEAD branch at a time"],
    [input.replace(head, "0".repeat(40)), "The push target is not the branch at the current HEAD"],
    [input.replaceAll("refs/heads/", "refs/tags/"), "The push target is not the branch at the current HEAD"],
  ] as const)
    expect(() => pushTarget(value, head)).toThrow(message);
});
it("未追跡・ステージ済み・未ステージの変更を拒否する", () => {
  const { root, git, input } = repo();
  let calls = 0;
  const run = () => {
    calls++;
    return true;
  };
  prePush(input, root, run);
  expect(calls).toBe(1);
  writeFileSync(join(root, "b.ts"), "");
  expect(() => prePush(input, root, run)).toThrow("uncommitted");
  git("add", "b.ts");
  expect(() => prePush(input, root, run)).toThrow("uncommitted");
  git("reset", "-q");
  rmSync(join(root, "b.ts"));
  writeFileSync(join(root, "a.ts"), "changed");
  expect(() => prePush(input, root, run)).toThrow("uncommitted");
  expect(calls).toBe(1);
});
it("rejects a failed full check and edits or commits made during the check", () => {
  const { root, git, input } = repo();
  expect(() => prePush(input, root, () => false)).toThrow("full check before push failed");
  expect(() =>
    prePush(input, root, () => {
      writeFileSync(join(root, "b.ts"), "");
      return true;
    }),
  ).toThrow("changed during the check");
  rmSync(join(root, "b.ts"));
  expect(() =>
    prePush(input, root, () => {
      git("-c", "user.name=Example", "-c", "user.email=example@example.com", "commit", "--allow-empty", "-qm", "During the check");
      return true;
    }),
  ).toThrow("changed during the check");
});
it("hookの導入はワークツリー別に設定し、既存の独自設定を置換しない", { timeout: HEAVY_TEST_TIMEOUT }, () => {
  const { root, git } = repo();
  const linked = mkdtempSync(join(tmpdir(), "ptica-linked-"));
  roots.push(linked);
  git("worktree", "add", "--detach", "-q", linked, "HEAD");
  installHooks(root);
  expect(git("config", "--worktree", "core.hooksPath")).toBe(".githooks");
  installHooks(root);
  expect(() =>
    execFileSync("git", ["config", "--get", "core.hooksPath"], { cwd: linked, stdio: "pipe", env: verificationEnvironment() }),
  ).toThrow(expect.objectContaining({ status: 1 }));
  git("config", "--worktree", "core.hooksPath", "custom-hooks");
  expect(() => installHooks(root)).toThrow("already");
  expect(git("config", "--worktree", "core.hooksPath")).toBe("custom-hooks");
});
