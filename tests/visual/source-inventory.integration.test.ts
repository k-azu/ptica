import { execFileSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { sourceInventory } from "./source-inventory.ts";

it("削除した追跡ファイルを読まず、未追跡ソースを含めてGit管理外の成果物を除外する", () => {
  const root = mkdtempSync(join(tmpdir(), "cupptx-source-inventory-"));
  try {
    execFileSync("git", ["init", "-q", root]);
    writeFileSync(join(root, ".gitignore"), "out/\n");
    writeFileSync(join(root, "removed.ts"), "export {};\n");
    execFileSync("git", ["add", ".gitignore", "removed.ts"], { cwd: root });
    rmSync(join(root, "removed.ts"));
    writeFileSync(join(root, "current.ts"), "export {};\n");
    mkdirSync(join(root, "out"));
    writeFileSync(join(root, "out", "local.txt"), "ローカル成果物");
    expect(sourceInventory(root).sort()).toEqual([".gitignore", "current.ts"]);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
