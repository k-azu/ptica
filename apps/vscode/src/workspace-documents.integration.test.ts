import { mkdtemp, readFile, rm, symlink } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { loadDocument } from "@ptica/extension-office/document";
import { expect, it } from "vitest";
import { decodeProject } from "./project.ts";
import { createProjectDocument, documentPath } from "./workspace-documents.ts";

it("同じディレクトリに複数文書を作り、既存文書と外部パスを保護する", async () => {
  const root = await mkdtemp(join(tmpdir(), "cupptx-documents-"));
  const outside = await mkdtemp(join(tmpdir(), "cupptx-outside-"));
  try {
    const a = await createProjectDocument(root, "slides/企画書.ptica.json");
    const b = await createProjectDocument(root, "slides/報告書.ptica.json");
    const archive = await createProjectDocument(root, "slides/画像同梱.ptica");
    expect(loadDocument(await readFile(archive)).deck.slides).toHaveLength(1);
    await expect(createProjectDocument(root, "slides/画像同梱.ptica")).rejects.toThrow();
    const original = await readFile(a, "utf8");
    expect(decodeProject(original).slides).toHaveLength(1);
    expect(a).not.toBe(b);
    const concurrent = await Promise.allSettled([
      createProjectDocument(root, "slides/同時.ptica.json"),
      createProjectDocument(root, "slides/同時.ptica.json"),
    ]);
    expect(concurrent.filter((r) => r.status === "fulfilled")).toHaveLength(1);
    await expect(createProjectDocument(root, "slides/企画書.ptica.json")).rejects.toMatchObject({ body: { code: "document-exists" } });
    expect(await readFile(a, "utf8")).toBe(original);
    await expect(documentPath(root, "../outside.ptica.json")).rejects.toMatchObject({ body: { code: "invalid-input" } });
    await expect(documentPath(root, "slides/wrong.json")).rejects.toMatchObject({ body: { code: "invalid-input" } });
    await symlink(outside, join(root, "outside"), "dir");
    await expect(createProjectDocument(root, "outside/leak.ptica.json")).rejects.toMatchObject({ body: { code: "invalid-input" } });
  } finally {
    await rm(root, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});

it("emptyの雛形はマスター・レイアウト・スライドを持たない文書を作る", async () => {
  const root = await mkdtemp(join(tmpdir(), "cupptx-documents-"));
  try {
    const json = decodeProject(await readFile(await createProjectDocument(root, "slides/空.ptica.json", "empty"), "utf8"));
    const archive = loadDocument(await readFile(await createProjectDocument(root, "slides/空.ptica", "empty"))).deck;
    for (const deck of [json, archive]) {
      expect(deck.slides).toEqual([]);
      expect(deck.masters ?? []).toEqual([]);
      expect(deck.masterLayouts ?? []).toEqual([]);
    }
    const standard = decodeProject(await readFile(await createProjectDocument(root, "slides/標準.ptica.json"), "utf8"));
    expect(standard.masters?.length).toBe(1);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
