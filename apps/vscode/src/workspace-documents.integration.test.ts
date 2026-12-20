import { mkdtemp, readFile, rm, symlink } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { loadDocument } from "../../../tests/fixtures/office-sdk.ts";
import { createProjectDocument, documentPath } from "./workspace-documents.ts";

it("creates documents in one folder and protects existing documents and paths outside the workspace", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-documents-"));
  const outside = await mkdtemp(join(tmpdir(), "ptica-outside-"));
  try {
    const a = await createProjectDocument(root, "slides/企画書.ptica");
    const b = await createProjectDocument(root, "slides/報告書.ptica");
    const original = await readFile(a);
    expect(loadDocument(original).deck.slides).toHaveLength(1);
    expect(a).not.toBe(b);
    const concurrent = await Promise.allSettled([
      createProjectDocument(root, "slides/同時.ptica"),
      createProjectDocument(root, "slides/同時.ptica"),
    ]);
    expect(concurrent.filter((r) => r.status === "fulfilled")).toHaveLength(1);
    await expect(createProjectDocument(root, "slides/企画書.ptica")).rejects.toMatchObject({ body: { code: "document-exists" } });
    expect(await readFile(a)).toEqual(original);
    await expect(documentPath(root, "../outside.ptica")).rejects.toMatchObject({ body: { code: "invalid-input" } });
    await expect(documentPath(root, "slides/wrong.json")).rejects.toMatchObject({ body: { code: "invalid-input" } });
    await symlink(outside, join(root, "outside"), "dir");
    await expect(createProjectDocument(root, "outside/leak.ptica")).rejects.toMatchObject({ body: { code: "invalid-input" } });
  } finally {
    await rm(root, { recursive: true, force: true });
    await rm(outside, { recursive: true, force: true });
  }
});

it("takes only .ptica paths, whatever the case of the extension", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-documents-"));
  try {
    for (const path of ["slides/old.ptica.json", "slides/deck.pptx", "slides/ptica"]) {
      await expect(createProjectDocument(root, path)).rejects.toMatchObject({
        body: { code: "invalid-input", error: expect.stringContaining("ending in .ptica") },
      });
      await expect(readFile(join(root, path))).rejects.toThrow(expect.objectContaining({ code: "ENOENT" }));
    }
    // VS Code opens the files with the slide editor whatever the case of their extension.
    expect(await documentPath(root, "slides/Old.PTICA")).toBe(join(root, "slides/Old.PTICA"));
    expect(loadDocument(await readFile(await createProjectDocument(root, "slides/New.PTICA"))).deck.slides).toHaveLength(1);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

it("creates a document without masters, layouts or slides from the empty template", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-documents-"));
  try {
    const deck = loadDocument(await readFile(await createProjectDocument(root, "slides/空.ptica", "empty"))).deck;
    expect(deck.slides).toEqual([]);
    expect(deck.masters ?? []).toEqual([]);
    expect(deck.masterLayouts ?? []).toEqual([]);
    const standard = loadDocument(await readFile(await createProjectDocument(root, "slides/標準.ptica"))).deck;
    expect(standard.masters?.length).toBe(1);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
