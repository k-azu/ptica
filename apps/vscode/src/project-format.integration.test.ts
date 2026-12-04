import { createHash } from "node:crypto";
import { createEmptyDeck, createFrame, createImage, createSlide, type Deck } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import type { Uri } from "vscode";
import { decodeProject, encodeProject, projectImages } from "./project.ts";
import { projectFormat } from "./project-format.ts";
import { SlideDocument, type SlideEdit } from "./slide-document.ts";

const uri = (path: string) => ({ path, toString: () => `file://${path}` }) as Uri;
const sha = (bytes: Uint8Array) => `assets/${createHash("sha256").update(bytes).digest("hex")}.bin`;
const image = (deck: Deck, id: string) => {
  deck.assets.push({ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides[0]!.elements.push(createImage(`${id}-element`, id, createFrame(0, 0, 100, 100)));
};

async function setup() {
  const files = new Map<string, Uint8Array>();
  const at = (document: Uri, path: string) => `${document.path.slice(0, document.path.lastIndexOf("/"))}/${path}`;
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.path)!),
    write: vi.fn(async (key: Uri, value: Uint8Array) => {
      files.set(key.path, value);
    }),
    remove: vi.fn(async (key: Uri) => {
      files.delete(key.path);
    }),
  };
  const assets = {
    read: vi.fn(async (document: Uri, path: string) => files.get(at(document, path)) ?? new Uint8Array()),
    write: vi.fn(async (document: Uri, path: string, bytes: Uint8Array) => {
      files.set(at(document, path), bytes);
    }),
    exists: async (document: Uri, path: string) => files.has(at(document, path)),
  };
  // An older document names the file of "legacy" by its asset ID. Newer ones list the files of images by content.
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  image(deck, "legacy");
  image(deck, "hashed");
  const legacy = new Uint8Array([1]),
    hashed = new Uint8Array([2]);
  files.set("/slides/assets/legacy.bin", legacy);
  files.set(`/slides/${sha(hashed)}`, hashed);
  const path = uri("/slides/deck.ptica.json");
  const text = encodeProject(deck, { hashed: sha(hashed) });
  files.set(path.path, new TextEncoder().encode(text));
  const doc = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets));
  const edits: SlideEdit[] = [];
  doc.onEdit = (edit) => edits.push(edit);
  const read = (key = path) => new TextDecoder().decode(files.get(key.path));
  return { doc, files, storage, assets, edits, path, text, read };
}

it("opens a .ptica.json document with the images in its folder and saves only the new ones", async () => {
  const { doc, files, storage, assets, edits, path, text, read } = await setup();
  expect([...doc.data.images.legacy!, ...doc.data.images.hashed!]).toEqual([1, 2]);
  const deck = structuredClone(doc.data.deck);
  image(deck, "added");
  const added = new Uint8Array([3]);
  doc.edit(deck, { ...doc.data.images, added });
  expect(storage.write).not.toHaveBeenCalled();
  expect(assets.write).not.toHaveBeenCalled();
  expect(doc.isDirty).toBe(true);
  edits[0]!.undo();
  expect(doc.isDirty).toBe(false);
  edits[0]!.redo();

  await doc.save();
  expect(doc.isDirty).toBe(false);
  expect(assets.write.mock.calls.map(([, file]) => file)).toEqual([sha(added)]);
  expect(files.get(`/slides/${sha(added)}`)).toBe(added);
  expect(projectImages(read())).toEqual({ hashed: projectImages(text).hashed, added: sha(added) });
  expect(read()).toBe(encodeProject(doc.data.deck, { hashed: projectImages(text).hashed!, added: sha(added) }));
  // Saving again writes the text only.
  doc.edit(decodeProject(read()), doc.data.images);
  await doc.save();
  expect(assets.write).toHaveBeenCalledTimes(1);
  expect(storage.write.mock.calls.map(([key]) => key.path)).toEqual([path.path, path.path]);
});

it("saves as another .ptica.json with all of its images, and only as a .ptica.json", async () => {
  const { doc, files, read } = await setup();
  const target = uri("/other/copy.ptica.json");
  await doc.saveAs(target);
  const images = projectImages(read(target));
  expect(Object.keys(images).sort()).toEqual(["hashed", "legacy"]);
  expect([...files.get(`/other/${images.legacy}`)!, ...files.get(`/other/${images.hashed}`)!]).toEqual([1, 2]);
  await expect(doc.saveAs(uri("/other/copy.ptica"))).rejects.toThrow(".ptica.json file");
});

it("restores an unsaved .ptica.json document from its backup, with images the folder does not have", async () => {
  const { doc, files, storage, path, read } = await setup();
  const deck = structuredClone(doc.data.deck);
  image(deck, "added");
  doc.edit(deck, { ...doc.data.images, added: new Uint8Array([3]) });
  const backup = await doc.backup(uri("/backup"));
  expect(read()).not.toContain('"added"');
  const assets = {
    read: async (_document: Uri, file: string) => files.get(`/slides/${file}`) ?? new Uint8Array(),
    write: async (_document: Uri, file: string, bytes: Uint8Array) => {
      files.set(`/slides/${file}`, bytes);
    },
    exists: async (_document: Uri, file: string) => files.has(`/slides/${file}`),
  };
  const restored = await SlideDocument.open(
    path,
    files.get(path.path)!,
    storage,
    projectFormat(assets),
    files.get(new URL(backup.id).pathname)!,
  );
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.assets.map((a) => a.id)).toEqual(["legacy", "hashed", "added"]);
  await restored.save();
  expect([...files.get(`/slides/${sha(new Uint8Array([3]))}`)!]).toEqual([3]);
  expect(decodeProject(read()).assets).toHaveLength(3);
});

it("reads the file and its images again on revert", async () => {
  const { doc, files, path } = await setup();
  doc.onRestore = vi.fn();
  const external = decodeProject(new TextDecoder().decode(files.get(path.path)));
  external.slides[0]!.notes = "changed outside";
  files.set(path.path, new TextEncoder().encode(encodeProject(external, projectImages(new TextDecoder().decode(files.get(path.path))))));
  await doc.revert();
  expect(doc.onRestore).toHaveBeenCalledWith(doc.data);
  expect(doc.data.deck.slides[0]!.notes).toBe("changed outside");
  expect([...doc.data.images.legacy!]).toEqual([1]);
});
