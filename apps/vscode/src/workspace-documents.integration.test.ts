import { mkdtemp, readFile, rm, symlink } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { loadDocument } from "@ptica/extension-office/document";
import { expect, it } from "vitest";
import { createProjectDocument, documentPath, folderPath, listedFrom, sameFileInVsCode } from "./workspace-documents.ts";

it("lists the names of folders only for a path that differs from the other one in case alone", () => {
  // A name that differs in more letters is found by the file system, which may ignore case.
  expect(listedFrom("/srv/Other.ptica", "/srv/a.ptica")).toBeUndefined();
  expect(listedFrom("/srv/A.ptica", "/srv/a.ptica")).toBe(2);
  expect(listedFrom("/srv/Slides/a.ptica", "/srv/slides/a.ptica")).toBe(2);
  expect(listedFrom("/srv/a.ptica", "/srv/a.ptica")).toBeUndefined();
  // A name at the root is listed in the root, and a drive is not listed.
  expect(listedFrom("/Deck.ptica", "/deck.ptica")).toBe(1);
  expect(folderPath("/Deck.ptica", 1)).toBe("/");
  expect(listedFrom("/C:/deck.ptica", "/c:/deck.ptica")).toBeUndefined();
  // The URIs of one file can name its drive in either case, so the names after the drive are compared.
  expect(listedFrom("/c:/x/B.ptica", "/C:/x/b.ptica")).toBe(3);
  expect(listedFrom("/c:/Deck.ptica", "/C:/deck.ptica")).toBe(2);
  expect(folderPath("/c:/Deck.ptica", 2)).toBe("/c:/");
});

it("takes paths that differ only in case for one file on Windows and macOS, as VS Code does", () => {
  // VS Code keeps the editor of a document at its old path when a rename changes only the case there.
  for (const platform of ["win32", "darwin"] as const) {
    expect(sameFileInVsCode("/c:/x/Été.ptica", "/C:/x/été.ptica", platform)).toBe(true);
    expect(sameFileInVsCode("/srv/Slides/a.ptica.json", "/srv/slides/a.ptica.json", platform)).toBe(true);
    expect(sameFileInVsCode("/srv/a.ptica", "/srv/b.ptica", platform)).toBe(false);
  }
  expect(sameFileInVsCode("/srv/Été.ptica", "/srv/été.ptica", "linux")).toBe(false);
  expect(sameFileInVsCode("/srv/été.ptica", "/srv/été.ptica", "linux")).toBe(true);
});

it("lists a drive root with its slash, since a drive letter alone is the current folder on that drive", () => {
  expect(folderPath("/c:/deck.ptica", 2)).toBe("/c:/");
  expect(folderPath("/c:/deck.ptica", 1)).toBe("/");
  expect(folderPath("/C:/slides/deck.ptica", 3)).toBe("/C:/slides");
  expect(folderPath("/srv/slides/deck.ptica", 2)).toBe("/srv");
});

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

it("opens existing .ptica.json documents but creates only .ptica documents", async () => {
  const root = await mkdtemp(join(tmpdir(), "ptica-documents-"));
  try {
    expect(await documentPath(root, "slides/既存.ptica.json")).toBe(join(root, "slides/既存.ptica.json"));
    await expect(createProjectDocument(root, "slides/新規.ptica.json")).rejects.toMatchObject({
      body: { code: "invalid-input", error: expect.stringContaining("ending in .ptica") },
    });
    await expect(readFile(join(root, "slides/新規.ptica.json"))).rejects.toThrow();
    // VS Code opens the files with the slide editors whatever the case of their extensions.
    expect(await documentPath(root, "slides/Old.PTICA.JSON")).toBe(join(root, "slides/Old.PTICA.JSON"));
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
