// 実際のprekとGitで、部分stageの保護とpush前検証の接続を確認する。
import { spawnSync } from "node:child_process";
import { chmodSync, copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { afterEach, expect, it } from "vitest";
import { verificationEnvironment } from "../../../tools/harness/git-env.ts";
import { installHooks } from "../../../tools/harness/install-hooks.ts";

const source = resolve(import.meta.dirname, "../../..");
const roots: string[] = [];
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});
function fixture() {
  const root = mkdtempSync(join(tmpdir(), "ptica-prek-"));
  roots.push(root);
  copyFileSync(resolve(source, "mise.toml"), join(root, "mise.toml"));
  const env = verificationEnvironment();
  const run = (cmd: string, args: string[]) =>
    spawnSync(cmd, args, { cwd: root, encoding: "utf8", timeout: 30_000, env: { ...env, MISE_TRUSTED_CONFIG_PATHS: root } });
  const git = (...args: string[]) => {
    const r = run("git", args);
    expect(r.status, r.stderr).toBe(0);
    return r.stdout.trim();
  };
  git("init", "-q");
  git("config", "user.name", "Example");
  git("config", "user.email", "example@example.com");
  writeFileSync(join(root, ".gitignore"), "node_modules/\nverified\n");
  symlinkSync(resolve(source, "node_modules"), join(root, "node_modules"), "dir");
  writeFileSync(join(root, "biome.json"), '{"formatter":{"indentStyle":"space"}}\n');
  copyFileSync(resolve(source, ".pre-commit-config.yaml"), join(root, ".pre-commit-config.yaml"));
  mkdirSync(join(root, ".githooks"));
  mkdirSync(join(root, "tools/harness"), { recursive: true });
  for (const name of ["pre-commit", "pre-push"]) {
    copyFileSync(resolve(source, `.githooks/${name}`), join(root, `.githooks/${name}`));
    chmodSync(join(root, `.githooks/${name}`), 0o755);
  }
  copyFileSync(resolve(source, "tools/harness/pre-push.ts"), join(root, "tools/harness/pre-push.ts"));
  writeFileSync(join(root, "package.json"), '{"private":true,"type":"module"}\n');
  copyFileSync(resolve(source, "tools/harness/git-env.ts"), join(root, "tools/harness/git-env.ts"));
  writeFileSync(join(root, "a.ts"), "export const a = 1;\n");
  git("add", ".");
  git("commit", "-qm", "初期状態");
  installHooks(root);
  return { root, run, git };
}
it("コミット時にステージ内容を検査し、未ステージの内容とindexを保持する", { timeout: 30_000 }, () => {
  const { root, git, run } = fixture();
  const staged = "export const a=2\n",
    unstaged = "export const a = 3;\n";
  writeFileSync(join(root, "a.ts"), staged);
  git("add", "a.ts");
  writeFileSync(join(root, "a.ts"), unstaged);
  const failed = run("git", ["commit", "-qm", "整形不足"]);
  expect(failed.status, failed.stdout + failed.stderr).not.toBe(0);
  expect(git("show", ":a.ts")).toBe(staged.trim());
  expect(readFileSync(join(root, "a.ts"), "utf8")).toBe(unstaged);
  git("add", "a.ts");
  const passed = run("git", ["commit", "-qm", "整形済み"]);
  expect(passed.status, passed.stdout + passed.stderr).toBe(0);
});
// Pushing through prek and Git hooks in temporary repositories takes up to 12 s in a full run.
it("実際のpushでprekの全件検証を呼び、失敗したpushはリモートを更新しない", { timeout: 60_000 }, () => {
  const { root, git, run } = fixture();
  // このfixtureだけは、全件検証の代わりに呼び出しを記録する小さなコマンドを使う。
  writeFileSync(join(root, "package.json"), JSON.stringify({ private: true, type: "module", scripts: { check: "node verify.cjs" } }));
  writeFileSync(
    join(root, "verify.cjs"),
    'if (process.env.GIT_DIR || process.env.GIT_WORK_TREE || process.env.GIT_INDEX_FILE) process.exit(1);\nrequire("node:fs").writeFileSync("verified", "ok");\n',
  );
  git("add", ".");
  // 新しいfixtureファイル自体を、実際のBiomeで整形してからcommitする。
  const format = run("pnpm", ["exec", "biome", "check", "--write", "package.json", "verify.cjs"]);
  expect(format.status, format.stderr).toBe(0);
  git("add", ".");
  git("commit", "-qm", "検証fixture");
  const remote = mkdtempSync(join(tmpdir(), "ptica-remote-"));
  roots.push(remote);
  git("init", "--bare", "-q", remote);
  git("remote", "add", "origin", remote);
  const pushed = run("git", ["push", "origin", "HEAD:refs/heads/test"]);
  expect(pushed.status, pushed.stdout + pushed.stderr).toBe(0);
  expect(readFileSync(join(root, "verified"), "utf8")).toBe("ok");
  const old = git("ls-remote", "origin", "refs/heads/test");
  writeFileSync(join(root, "verify.cjs"), "process.exit(1);\n");
  git("add", ".");
  git("commit", "-qm", "検証失敗fixture");
  const rejected = run("git", ["push", "origin", "HEAD:refs/heads/test"]);
  expect(rejected.status).not.toBe(0);
  expect(git("ls-remote", "origin", "refs/heads/test")).toBe(old);
});
