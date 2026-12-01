import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { editedFiles, handleEdit } from "../../../tools/harness/edit-hook.ts";

const roots: string[] = [];
function repo() {
  const root = mkdtempSync(join(tmpdir(), "cupptx-edit-"));
  roots.push(root);
  return root;
}
afterEach(() => {
  for (const root of roots.splice(0)) rmSync(root, { recursive: true, force: true });
});
it("Claudeの編集は指定ファイルだけを引数として整形する", () => {
  const root = repo(),
    file = join(root, "space $(example).ts");
  writeFileSync(file, "");
  const calls: string[][] = [];
  handleEdit({ tool_name: "Edit", tool_input: { file_path: file } }, root, (files) => {
    calls.push(files);
  });
  expect(calls).toEqual([[file]]);
});
it("Codexの複数ファイルpatchで追加・更新・移動先を拾い、削除を除く", () => {
  const root = repo();
  for (const name of ["a.ts", "b.ts", "new.ts"]) writeFileSync(join(root, name), "");
  expect(
    editedFiles(
      {
        tool_name: "apply_patch",
        tool_input: {
          command:
            "*** Begin Patch\n*** Add File: a.ts\n*** Update File: b.ts\n*** Update File: old.ts\n*** Move to: new.ts\n*** Delete File: gone.ts\n*** End Patch",
        },
      },
      root,
    ),
  ).toEqual(["a.ts", "b.ts", "new.ts"].map((name) => join(root, name)));
});
it("外部パス・外部へのsymlink・ローカル成果物を整形しない", () => {
  const root = repo(),
    outside = repo();
  writeFileSync(join(outside, "a.ts"), "");
  symlinkSync(join(outside, "a.ts"), join(root, "link.ts"));
  mkdirSync(join(root, "note"));
  writeFileSync(join(root, "note/a.ts"), "");
  for (const file of [join(outside, "a.ts"), join(root, "link.ts"), join(root, "note/a.ts")])
    expect(editedFiles({ tool_name: "Write", tool_input: { file_path: file } }, root)).toEqual([]);
});
it("Bashの実行からファイル名を推測せず、整形の失敗を握りつぶさない", () => {
  const root = repo();
  writeFileSync(join(root, "a.ts"), "");
  expect(editedFiles({ tool_name: "Bash", tool_input: { command: "*** Add File: a.ts" } }, root)).toEqual([]);
  expect(() =>
    handleEdit({ tool_name: "Write", tool_input: { file_path: "a.ts" } }, root, () => {
      throw new Error("lint失敗");
    }),
  ).toThrow("lint失敗");
});
