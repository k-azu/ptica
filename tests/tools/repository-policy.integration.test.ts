import { execFileSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";
import { repositoryViolations } from "../../tools/repository-policy.ts";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));
const files = execFileSync("git", ["ls-files", "-z", "--cached", "--others", "--exclude-standard"], { cwd: root })
  .toString()
  .split("\0")
  .filter(Boolean);

it("個人パスと端末構成を検出し、値をエラーへ転載しない", () => {
  const slash = "/";
  const backslash = String.fromCharCode(92);
  const samples = [
    ["readme.md", ["", "home", "example", "work"].join(slash)],
    ["readme.md", ["", "Users", "example", "project"].join(slash)],
    ["sample.ts", ["C:", "Users", "example", "work"].join(backslash)],
    ["sample.json", JSON.stringify({ path: ["C:", "Users", "example", "work"].join(backslash) })],
    ["readme.md", ["G:", "マイドライブ", "slides"].join(backslash)],
    ["readme.md", ["", "mnt", "d", "private", "slides"].join(slash)],
    ["readme.md", ["", "Volumes", "private", "slides"].join(slash)],
    ["readme.md", ["OneDrive", "private"].join(slash)],
    ["environment.json", JSON.stringify({ cpu: "example processor", ramMiB: 1024 })],
    ["environment.json", JSON.stringify({ reportedEnvironment: "example environment" })],
  ];
  for (const [path, text] of samples) {
    const found = repositoryViolations(path!, text!);
    expect(found.length, path).toBeGreaterThan(0);
    expect(JSON.stringify(found)).not.toContain(text);
  }
  for (const text of [
    "out/reference/input.pdf",
    "$HOME/project",
    "<workspace>/input.pdf",
    "https://github.com/example/project",
    "name@example.com",
  ]) {
    expect(repositoryViolations("README.md", text)).toEqual([]);
  }
  expect(repositoryViolations("fonts.conf", ["", "mnt", "c", "Windows", "Fonts"].join(slash))).toEqual([]);
});

it("リポジトリへ個人パス・端末構成・ローカル成果物を追加しない", () => {
  const failures: string[] = [];
  for (const path of files) {
    if (!existsSync(resolve(root, path))) continue;
    // 強制追加されたローカル成果物も検出する。
    if (/^(?:out|note|\.harness|\.ptica|slides)\//.test(path) || (/(?:^|\/)\.env(?:\.|$)/.test(path) && !path.endsWith(".example"))) {
      failures.push(`${path}: ローカル成果物`);
      continue;
    }
    const bytes = readFileSync(resolve(root, path));
    if (bytes.includes(0)) continue;
    for (const { line, rule } of repositoryViolations(path, bytes.toString("utf8"))) failures.push(`${path}:${line}: ${rule}`);
  }
  const messages = execFileSync("git", ["log", "--all", "--format=%B"], { cwd: root }).toString();
  for (const { line, rule } of repositoryViolations("commit-message", messages)) failures.push(`commit-message:${line}: ${rule}`);
  expect(failures).toEqual([]);
});

it("uses Ptica names instead of the former project name in paths and file contents", () => {
  // Split so that this check does not match itself.
  const former = new RegExp(["cup", "ptx"].join(""), "i");
  const failures: string[] = [];
  for (const path of files) {
    if (former.test(path)) failures.push(path);
    if (!existsSync(resolve(root, path))) continue;
    const bytes = readFileSync(resolve(root, path));
    if (bytes.includes(0)) continue;
    bytes
      .toString("utf8")
      .split(/\r?\n/)
      .forEach((line, index) => {
        if (former.test(line)) failures.push(`${path}:${index + 1}`);
      });
  }
  expect(failures).toEqual([]);
});

it("Markdownのローカルリンク先が存在する", () => {
  for (const path of files.filter((path) => path.endsWith(".md") && existsSync(resolve(root, path)))) {
    const text = readFileSync(resolve(root, path), "utf8").replace(/```[\s\S]*?```/g, "");
    for (const match of text.matchAll(/\]\(([^\s)]+\.md)(?:#[^)]*)?\)/g)) {
      if (/^[a-z]+:/i.test(match[1]!)) continue;
      expect(existsSync(resolve(root, dirname(path), match[1]!)), `${path}: ${match[1]}`).toBe(true);
    }
  }
});
