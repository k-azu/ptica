// Configure this Git worktree to use the repository's pre-commit and pre-push hooks.
// Run `pnpm hooks:install` once in each worktree.

import { spawnSync } from "node:child_process";
import { existsSync } from "node:fs";
import { resolve } from "node:path";
export function installHooks(cwd: string) {
  const git = (...args: string[]) => {
    const r = spawnSync("git", args, { cwd, encoding: "utf8" });
    if (r.status !== 0 && !(args[0] === "config" && args.includes("--get") && r.status === 1))
      throw new Error("Git hook設定に失敗しました。");
    return r.stdout.trim();
  };
  const existing = git("config", "--get", "core.hooksPath");
  if (existing && existing !== ".githooks") throw new Error("既存のcore.hooksPathがあります。既存hookとの統合を確認してください。");
  if (!existing) {
    for (const name of ["pre-commit", "pre-push"]) {
      if (existsSync(resolve(cwd, git("rev-parse", "--git-path", `hooks/${name}`))))
        throw new Error("既存のGit hookがあります。既存hookとの統合を確認してください。");
    }
  }
  // これらが共通設定にある特殊な構成は、自動でworktreeConfigへ移行しない。
  if (git("config", "--local", "--get", "core.worktree") || git("config", "--local", "--get", "core.bare") === "true")
    throw new Error("このGit構成ではworktree別設定への手動移行が必要です。");
  git("config", "--local", "extensions.worktreeConfig", "true");
  git("config", "--worktree", "core.hooksPath", ".githooks");
}
if (import.meta.main) {
  installHooks(process.cwd());
  console.log("このワークツリーにcommit/push前の検証を設定しました。");
}
