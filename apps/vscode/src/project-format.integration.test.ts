import { createHash } from "node:crypto";
import { createEmptyDeck, createFrame, createImage, createSlide, type Deck } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import type { Uri } from "vscode";
import { MAX_DOCUMENT_FILE_BYTES, MAX_PROJECT_TEXT_BYTES } from "./document-format.ts";
import { decodeProject, encodeProject, projectImages } from "./project.ts";
import { projectFormat } from "./project-format.ts";
import { SlideDocument, type SlideEdit } from "./slide-document.ts";

const uri = (path: string) => ({ path, toString: () => `file://${path}` }) as Uri;
const sha = (bytes: Uint8Array) => `assets/${createHash("sha256").update(bytes).digest("hex")}.bin`;
const image = (deck: Deck, id: string) => {
  deck.assets.push({ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides[0]!.elements.push(createImage(`${id}-element`, id, createFrame(0, 0, 100, 100)));
};

async function setup(maxTextBytes?: number) {
  const files = new Map<string, Uint8Array>();
  const at = (document: Uri, path: string) => `${document.path.slice(0, document.path.lastIndexOf("/"))}/${path}`;
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.path)!),
    exists: vi.fn(async (key: Uri) => files.has(key.path)),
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
    size: vi.fn(async (document: Uri, path: string) => files.get(at(document, path))?.length),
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
  const doc = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets, maxTextBytes));
  const edits: SlideEdit[] = [];
  doc.onEdit = (edit) => edits.push(edit);
  const read = (key = path) => new TextDecoder().decode(files.get(key.path));
  return { doc, files, storage, assets, edits, path, text, read, legacy, hashed };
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

it("backs up a .ptica.json document with all its images, without writing into its folder", async () => {
  const { doc, files, storage, assets, path, read, legacy, hashed } = await setup();
  const deck = structuredClone(doc.data.deck);
  image(deck, "added");
  const added = new Uint8Array([3]);
  doc.edit(deck, { ...doc.data.images, added });
  const backup = await doc.backup(uri("/backup"));
  expect(assets.write).not.toHaveBeenCalled();
  expect(files.has(`/slides/${sha(added)}`)).toBe(false);
  expect(read()).not.toContain('"added"');
  // The backup holds all images, since Git may remove or change their files before it is restored, and the SHA-256 of
  // the files that hold them.
  const bytes = files.get(new URL(backup.id).pathname)!;
  expect(new TextDecoder().decode(bytes)).toContain('"images":[["legacy",1],["hashed",1],["added",1]]');
  expect(new TextDecoder().decode(bytes)).toContain(`"files":[["legacy","${createHash("sha256").update(legacy).digest("hex")}"]`);
  assets.read.mockClear();
  const restored = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup: bytes });
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.assets.map((a) => a.id)).toEqual(["legacy", "hashed", "added"]);
  expect([...restored.data.images.added!]).toEqual([3]);
  expect(restored.data.images.legacy).toEqual(legacy);
  expect(restored.data.images.hashed).toEqual(hashed);
  await restored.save();
  expect(files.get(`/slides/${sha(added)}`)).toEqual(added);
  expect(decodeProject(read()).assets).toHaveLength(3);
});

it("restores a backup whose image files are gone, and writes them again on save", async () => {
  const { doc, files, storage, assets, path, text, hashed } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "unsaved";
  doc.edit(deck, doc.data.images);
  const backup = files.get(new URL((await doc.backup(uri("/backup"))).id).pathname)!;
  // Git removed an image file while VS Code was closed.
  files.delete(`/slides/${projectImages(text).hashed}`);
  const restored = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup });
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  expect(restored.data.images.hashed).toEqual(hashed);
  await restored.save();
  expect(files.get(`/slides/${projectImages(text).hashed}`)).toEqual(hashed);
  // When the file changed too, the save reports it.
  const onDisk = decodeProject(text);
  onDisk.slides[0]!.notes = "from Git";
  files.set(path.path, new TextEncoder().encode(encodeProject(onDisk, projectImages(text))));
  const again = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup });
  expect(again.data.deck.slides[0]!.notes).toBe("unsaved");
  await expect(again.save()).rejects.toThrow("changed externally");
});

it("backs up a .ptica.json document as an archive with all images when it cannot check its files", async () => {
  const { doc, files, storage, assets, path } = await setup();
  const deck = structuredClone(doc.data.deck);
  image(deck, "added");
  doc.edit(deck, { ...doc.data.images, added: new Uint8Array([3]) });
  assets.size.mockRejectedValueOnce(new Error("permission denied"));
  const backup = await doc.backup(uri("/backup"));
  const restored = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), {
    backup: files.get(new URL(backup.id).pathname)!,
  });
  expect([...restored.data.images.added!]).toEqual([3]);
});

it("reads and saves .ptica.json text larger than a .ptica file, as text documents did", async () => {
  const { doc, storage } = await setup();
  await doc.reload();
  expect(storage.read).toHaveBeenLastCalledWith(expect.anything(), MAX_PROJECT_TEXT_BYTES);
  expect(MAX_PROJECT_TEXT_BYTES).toBeGreaterThan(MAX_DOCUMENT_FILE_BYTES);
});

it("keeps the line breaks and the byte order mark of the file, as a text editor did", async () => {
  const { files, storage, assets, path, text } = await setup();
  const windows = new TextEncoder().encode(`\uFEFF${text.replaceAll("\n", "\r\n")}`);
  files.set(path.path, windows);
  const doc = await SlideDocument.open(path, windows, storage, projectFormat(assets));
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "edited";
  doc.edit(deck, doc.data.images);
  await doc.save();
  const saved = files.get(path.path)!;
  expect([...saved.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
  const decoded = new TextDecoder().decode(saved);
  expect(decoded.split("\r\n").length).toBeGreaterThan(10);
  expect(decoded.replaceAll("\r\n", "")).not.toContain("\n");
  expect(decodeProject(decoded).slides[0]!.notes).toBe("edited");
  // A file with line feeds keeps them.
  const unix = await SlideDocument.open(path, new TextEncoder().encode(text), storage, projectFormat(assets));
  files.set(path.path, new TextEncoder().encode(text));
  unix.edit(deck, unix.data.images);
  await unix.save();
  const plain = files.get(path.path)!;
  expect(plain[0]).not.toBe(0xef);
  expect(new TextDecoder().decode(plain)).not.toContain("\r");
});

it("keeps the line breaks and the byte order mark of a file that does not open when a backup restores the document", async () => {
  const { files, storage, assets, path, text } = await setup();
  const windows = new TextEncoder().encode(`\uFEFF${text.replaceAll("\n", "\r\n")}`);
  files.set(path.path, windows);
  const doc = await SlideDocument.open(path, windows, storage, projectFormat(assets));
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "unsaved";
  doc.edit(deck, doc.data.images);
  const backup = await doc.backup(uri("/backup"));
  // Git removes an image file while VS Code is closed, so only the backup opens.
  files.delete("/slides/assets/legacy.bin");
  const restored = await SlideDocument.open(path, windows, storage, projectFormat(assets), {
    backup: files.get(new URL(backup.id).pathname)!,
  });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  await restored.save();
  const saved = files.get(path.path)!;
  expect([...saved.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
  expect(new TextDecoder().decode(saved).replaceAll("\r\n", "")).not.toContain("\n");
});

it("reports a text over the limit before it builds its line breaks, and a text longer than a string can be", async () => {
  const { files, storage, assets, path, text } = await setup();
  const windows = new TextEncoder().encode(text.replaceAll("\n", "\r\n"));
  files.set(path.path, windows);
  // The text fits with line feeds but not with its line breaks.
  const doc = await SlideDocument.open(path, windows, storage, projectFormat(assets, text.length + 8));
  doc.edit(structuredClone(doc.data.deck), doc.data.images);
  const replaceAll = vi.spyOn(String.prototype, "replaceAll");
  try {
    await expect(doc.save()).rejects.toThrow("must be at most");
    expect(replaceAll).not.toHaveBeenCalled();
  } finally {
    replaceAll.mockRestore();
  }
  const stringify = vi.spyOn(JSON, "stringify").mockImplementationOnce(() => {
    throw new RangeError("Invalid string length");
  });
  try {
    await expect(doc.save()).rejects.toThrow("must be at most");
  } finally {
    stringify.mockRestore();
  }
  expect(files.get(path.path)).toBe(windows);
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

it("opens images of any total size and limits only the saved text to what the extension reads", async () => {
  const { doc, files, assets, storage, path } = await setup(6000);
  // The images are larger than the limit of the text.
  const deck = structuredClone(doc.data.deck);
  image(deck, "large");
  const large = new Uint8Array(10000).fill(7);
  doc.edit(deck, { ...doc.data.images, large });
  await doc.save();
  const reopened = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets, 6000));
  expect(reopened.data.images.large).toEqual(large);
  // A text over the limit is not saved, and none of its images are written.
  const long = structuredClone(doc.data.deck);
  long.slides[0]!.notes = "x".repeat(8000);
  image(long, "unsaved");
  const unsaved = new Uint8Array([9]);
  doc.edit(long, { ...doc.data.images, unsaved });
  const written = assets.write.mock.calls.length;
  await expect(doc.save()).rejects.toThrow("Document files must be at most 6000 bytes.");
  expect(assets.write).toHaveBeenCalledTimes(written);
  expect(files.has(`/slides/${sha(unsaved)}`)).toBe(false);
});

it("keeps the image files of a renamed document and writes no copies", async () => {
  const { doc, files, storage, assets, path, read, legacy, text } = await setup();
  doc.edit(structuredClone(doc.data.deck), doc.data.images);
  const history = doc.captureHistory();
  // The renamed document takes over the versions and their images without reading the folder.
  const renamed = await SlideDocument.open(uri("/slides/renamed.ptica.json"), files.get(path.path)!, storage, projectFormat(assets), {
    history,
  });
  files.set("/slides/renamed.ptica.json", files.get(path.path)!);
  await renamed.save();
  expect(assets.write).not.toHaveBeenCalled();
  expect(projectImages(read(uri("/slides/renamed.ptica.json")))).toEqual(projectImages(text));
  expect(files.get("/slides/assets/legacy.bin")).toBe(legacy);
});

it("names every image of a saved document by its own file, also when assets share bytes", async () => {
  const { doc, files, storage, assets, path, read } = await setup();
  // The same bytes as the older file of "legacy", under another asset ID, and an asset ID that is a property of objects.
  const deck = structuredClone(doc.data.deck);
  const protoId = "__proto__";
  image(deck, "copy");
  image(deck, protoId);
  const proto = new Uint8Array([4]);
  doc.edit(deck, { ...doc.data.images, copy: doc.data.images.legacy!, [protoId]: proto });
  await doc.save();
  const images = projectImages(read());
  expect(images.copy).toBe(sha(doc.data.images.legacy!));
  expect(images[protoId]).toBe(sha(proto));
  expect("legacy" in images).toBe(false);
  const reopened = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets));
  expect([...reopened.data.images.copy!, ...reopened.data.images[protoId]!]).toEqual([1, 4]);
});

it("parses the text of a .ptica.json file once to open it", async () => {
  const { files, storage, assets, path } = await setup();
  const parse = vi.spyOn(JSON, "parse");
  try {
    await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets));
    expect(parse).toHaveBeenCalledOnce();
  } finally {
    parse.mockRestore();
  }
});

it("writes the images of a document moved to another folder, so that its file opens there", async () => {
  const { doc, files, storage, assets, path, legacy, hashed } = await setup();
  const history = doc.captureHistory();
  const target = uri("/other/deck.ptica.json");
  files.set(target.path, files.get(path.path)!);
  const moved = await SlideDocument.open(target, files.get(target.path)!, storage, projectFormat(assets), { history, moved: true });
  expect(moved.isDirty).toBe(false);
  expect(files.get("/other/assets/legacy.bin")).toBe(legacy);
  expect(files.get(`/other/${sha(hashed)}`)).toBe(hashed);
  const reopened = await SlideDocument.open(target, files.get(target.path)!, storage, projectFormat(assets));
  expect([...reopened.data.images.legacy!, ...reopened.data.images.hashed!]).toEqual([1, 2]);
  // A rename in the same folder writes no image.
  assets.write.mockClear();
  await SlideDocument.open(uri("/slides/renamed.ptica.json"), files.get(path.path)!, storage, projectFormat(assets), { history });
  expect(assets.write).not.toHaveBeenCalled();
  // A file of another image under the older name is not replaced. The moved file names its own image instead.
  const other = new Uint8Array([9]);
  files.set("/third/assets/legacy.bin", other);
  files.set("/third/deck.ptica.json", files.get(path.path)!);
  const third = await SlideDocument.open(uri("/third/deck.ptica.json"), files.get(path.path)!, storage, projectFormat(assets), {
    history,
    moved: true,
  });
  expect(files.get("/third/assets/legacy.bin")).toBe(other);
  expect(projectImages(new TextDecoder().decode(files.get("/third/deck.ptica.json"))).legacy).toBe(sha(legacy));
  expect(third.isDirty).toBe(false);
  const reopened3 = await SlideDocument.open(
    uri("/third/deck.ptica.json"),
    files.get("/third/deck.ptica.json")!,
    storage,
    projectFormat(assets),
  );
  expect(reopened3.data.images.legacy).toEqual(legacy);
  // The renamed document saves without reporting a change on disk.
  await third.save();
});

it("writes an image file again when the file with its name was cut short", async () => {
  const { doc, files, storage, assets, path } = await setup();
  const deck = structuredClone(doc.data.deck);
  image(deck, "added");
  const added = new Uint8Array([3, 4, 5]);
  // An earlier save was interrupted while it wrote the image.
  files.set(`/slides/${sha(added)}`, new Uint8Array([3]));
  doc.edit(deck, { ...doc.data.images, added });
  await doc.save();
  expect(files.get(`/slides/${sha(added)}`)).toBe(added);
  // A document moved to a folder with such a file also writes it again.
  const history = doc.captureHistory();
  files.set("/other/deck.ptica.json", files.get(path.path)!);
  files.set(`/other/${sha(added)}`, new Uint8Array([3]));
  await SlideDocument.open(uri("/other/deck.ptica.json"), files.get(path.path)!, storage, projectFormat(assets), { history, moved: true });
  expect(files.get(`/other/${sha(added)}`)).toBe(added);
});

it("reports an image file that changed on disk before a rename in its folder, instead of naming another file", async () => {
  const { doc, files, storage, assets, path, legacy } = await setup();
  doc.edit(structuredClone(doc.data.deck), doc.data.images);
  const history = doc.captureHistory();
  // Git replaced the image file under the older name, and then the document was renamed in its folder.
  const pulled = new Uint8Array([9]);
  files.set("/slides/assets/legacy.bin", pulled);
  const target = uri("/slides/renamed.ptica.json");
  files.set(target.path, files.get(path.path)!);
  files.delete(path.path);
  const renamed = await SlideDocument.open(target, files.get(target.path)!, storage, projectFormat(assets), { history });
  // The file still names the pulled image, and a save reports the change instead of undoing it.
  expect(files.get("/slides/assets/legacy.bin")).toBe(pulled);
  expect(projectImages(new TextDecoder().decode(files.get(target.path))).legacy).toBeUndefined();
  expect(renamed.data.images.legacy).toBe(legacy);
  await expect(renamed.save()).rejects.toThrow("changed externally");
  expect(files.get("/slides/assets/legacy.bin")).toBe(pulled);
});

it("reports a save of a backup whose image file changed before it was restored", async () => {
  const { doc, files, storage, assets, path, read, legacy } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "unsaved";
  doc.edit(deck, doc.data.images);
  const backup = files.get(new URL((await doc.backup(uri("/backup"))).id).pathname)!;
  // A pull while VS Code was closed replaced the image file under the older name, but not the document's file.
  const pulled = new Uint8Array([9]);
  files.set("/slides/assets/legacy.bin", pulled);
  const restored = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  expect(restored.data.images.legacy).toEqual(legacy);
  await expect(restored.save()).rejects.toThrow("changed externally");
  expect(files.get("/slides/assets/legacy.bin")).toBe(pulled);
  // A backup of unchanged files saves, and keeps using them.
  files.set("/slides/assets/legacy.bin", legacy);
  const same = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup });
  await same.save();
  expect(projectImages(read()).legacy).toBeUndefined();
  expect(decodeProject(read()).slides[0]!.notes).toBe("unsaved");
});

it("reports a save of a backup taken after an image file changed on disk", async () => {
  const { doc, files, storage, assets, path, text, legacy } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "unsaved";
  doc.edit(deck, doc.data.images);
  // A checkout replaces an image file while the document has unsaved edits, which then do not save.
  const pulled = new Uint8Array([9]);
  files.set("/slides/assets/legacy.bin", pulled);
  expect(await doc.reload(undefined, [uri("/slides/assets/legacy.bin")])).toBe(true);
  await expect(doc.save()).rejects.toThrow("changed externally");
  // VS Code backs the document up, exits, and restores it.
  const backup = files.get(new URL((await doc.backup(uri("/backup"))).id).pathname)!;
  const restored = await SlideDocument.open(path, files.get(path.path)!, storage, projectFormat(assets), { backup });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  expect(restored.data.images.legacy).toEqual(legacy);
  await expect(restored.save()).rejects.toThrow("changed externally");
  expect(files.get("/slides/assets/legacy.bin")).toBe(pulled);
  expect(new TextDecoder().decode(files.get(path.path))).toBe(text);
});

it("reads a document again when an image file changes under a drive letter in another case", async () => {
  // The text of a URI has its drive letter in lower case, and its path keeps the case it was given.
  const at = (path: string) => ({ path, toString: () => `file://${path.replace(/^\/C:/, "/c:")}` }) as Uri;
  const files = new Map<string, Uint8Array>();
  const key = (path: string) => path.replace(/^\/c:/, "/C:");
  const storage = {
    read: vi.fn(async (file: Uri) => files.get(key(file.path))!),
    exists: vi.fn(async (file: Uri) => files.has(key(file.path))),
    write: vi.fn(async (file: Uri, value: Uint8Array) => {
      files.set(key(file.path), value);
    }),
    remove: vi.fn(async () => {}),
  };
  const assets = {
    read: vi.fn(async (_document: Uri, path: string) => files.get(`/C:/slides/${path}`) ?? new Uint8Array()),
    write: vi.fn(async (_document: Uri, path: string, bytes: Uint8Array) => {
      files.set(`/C:/slides/${path}`, bytes);
    }),
    size: vi.fn(async (_document: Uri, path: string) => files.get(`/C:/slides/${path}`)?.length),
  };
  const deck = decodeProject((await setup()).text);
  files.set("/C:/slides/assets/legacy.bin", new Uint8Array([1]));
  files.set(`/C:/slides/${sha(new Uint8Array([2]))}`, new Uint8Array([2]));
  const path = at("/C:/slides/deck.ptica.json");
  const text = new TextEncoder().encode(encodeProject(deck, { hashed: sha(new Uint8Array([2])) }));
  files.set(path.path, text);
  const doc = await SlideDocument.open(path, text, storage, projectFormat(assets));
  doc.edit({ ...doc.data.deck, slides: doc.data.deck.slides.map((slide) => ({ ...slide, notes: "unsaved" })) }, doc.data.images);
  files.set("/C:/slides/assets/legacy.bin", new Uint8Array([9]));
  expect(await doc.reload(undefined, [at("/c:/slides/assets/legacy.bin")])).toBe(true);
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(files.get(path.path)).toBe(text);
});

it("keeps using the files of its folder after Save As to another folder", async () => {
  const { doc, files, path } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "copied";
  doc.edit(deck, doc.data.images);
  await doc.saveAs(uri("/other/copy.ptica.json"));
  expect(files.has("/other/copy.ptica.json")).toBe(true);
  // Git replaces an image file of the document, and the watcher reports it.
  files.set("/slides/assets/legacy.bin", new Uint8Array([9]));
  await doc.reload(async () => true, [uri("/slides/assets/legacy.bin")]);
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(files.get("/slides/assets/legacy.bin")).toEqual(new Uint8Array([9]));
  expect(new TextDecoder().decode(files.get(path.path))).not.toContain("copied");
});

it("reads a document again when an image file it uses changes on disk", async () => {
  const { doc, files, path, legacy } = await setup();
  const updated = new Uint8Array([1, 1]);
  files.set("/slides/assets/legacy.bin", updated);
  // A file that the document does not use changes nothing.
  files.set("/slides/assets/unused.bin", new Uint8Array([9]));
  expect(await doc.reload(undefined, [uri("/slides/assets/unused.bin")])).toBe(true);
  expect(doc.data.images.legacy).toBe(legacy);
  expect(await doc.reload(undefined, [uri("/slides/assets/legacy.bin")])).toBe(true);
  expect(doc.data.images.legacy).toEqual(updated);
  expect(doc.isDirty).toBe(false);
  // The document reads the file it uses, so a save does not report it.
  doc.edit(structuredClone(doc.data.deck), doc.data.images);
  await doc.save();
  expect(projectImages(new TextDecoder().decode(files.get(path.path))).legacy).toBeUndefined();
});

it("reports an image file that changed on disk when the document saves, and Save As copies the image in memory", async () => {
  const { doc, files, path, text, legacy } = await setup();
  const updated = new Uint8Array([1, 1]);
  files.set("/slides/assets/legacy.bin", updated);
  // The unsaved edits stay, and saving them does not write the image of the document over the changed file.
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "Unsaved";
  doc.edit(deck, doc.data.images);
  expect(await doc.reload(undefined, [uri("/slides/assets/legacy.bin")])).toBe(true);
  expect(doc.data.deck.slides[0]!.notes).toBe("Unsaved");
  await expect(doc.save()).rejects.toThrow("A file that the document uses changed externally");
  expect(new TextDecoder().decode(files.get(path.path))).toBe(text);
  await doc.saveAs(uri("/slides/copy.ptica.json"));
  expect(projectImages(new TextDecoder().decode(files.get("/slides/copy.ptica.json"))).legacy).toBe(sha(legacy));
  expect(files.get(`/slides/${sha(legacy)}`)).toEqual(legacy);
  await expect(doc.save()).rejects.toThrow("A file that the document uses changed externally");
  expect(files.get("/slides/assets/legacy.bin")).toBe(updated);
});

it("reports an image file whose size changed on disk when the document saves without a report of the change", async () => {
  const { doc, files, path, text } = await setup();
  files.set("/slides/assets/legacy.bin", new Uint8Array([1, 1]));
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "Unsaved";
  doc.edit(deck, doc.data.images);
  await expect(doc.save()).rejects.toThrow("A file that the document uses changed externally");
  expect(new TextDecoder().decode(files.get(path.path))).toBe(text);
});

it("saves as a file whose extension has other letter cases", async () => {
  const { doc, files } = await setup();
  await doc.saveAs(uri("/slides/Copy.PTICA.JSON"));
  expect(files.has("/slides/Copy.PTICA.JSON")).toBe(true);
});

it("saves again once an image file that changed on disk changes back", async () => {
  const { doc, files, legacy } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.slides[0]!.notes = "Unsaved";
  doc.edit(deck, doc.data.images);
  files.set("/slides/assets/legacy.bin", new Uint8Array([1, 1]));
  await doc.reload(undefined, [uri("/slides/assets/legacy.bin")]);
  await expect(doc.save()).rejects.toThrow("changed externally");
  // A checkout back puts the same bytes back.
  files.set("/slides/assets/legacy.bin", legacy);
  await doc.reload(undefined, [uri("/slides/assets/legacy.bin")]);
  await doc.save();
  expect(doc.isDirty).toBe(false);
  // The save also checks the file again without a report of the watcher.
  files.set("/slides/assets/legacy.bin", new Uint8Array([7]));
  await doc.reload(undefined, [uri("/slides/assets/legacy.bin")]);
  files.set("/slides/assets/legacy.bin", legacy);
  doc.edit(structuredClone(doc.data.deck), doc.data.images);
  await doc.save();
  expect(doc.isDirty).toBe(false);
});

it("keeps the image files that a read finds only when the document takes the data", async () => {
  const { doc, files, assets, edits, legacy } = await setup();
  const updated = new Uint8Array([1, 1]);
  files.set("/slides/assets/legacy.bin", updated);
  // An edit arrives while the read of the changed image file is under way, so the document keeps its version.
  const edit = structuredClone(doc.data.deck);
  edit.slides[0]!.notes = "Typed";
  const read = assets.read.getMockImplementation()!;
  assets.read.mockImplementationOnce(async (document, path) => {
    doc.edit(edit, doc.data.images);
    return read(document, path);
  });
  await doc.reload(undefined, [uri("/slides/assets/legacy.bin")]);
  expect(doc.data.images.legacy).toBe(legacy);
  expect(doc.isDirty).toBe(true);
  // The changed file is still reported, and read once the document has no unsaved edits.
  await expect(doc.save()).rejects.toThrow("changed externally");
  edits.at(-1)!.undo();
  expect(doc.isDirty).toBe(false);
  await doc.reload();
  expect(doc.data.images.legacy).toEqual(updated);
});

it("reports a .ptica.json that is not UTF-8 text instead of replacing its bytes", async () => {
  const { files, storage, assets } = await setup();
  const path = uri("/slides/utf16.ptica.json");
  const text = new Uint8Array([0xff, 0xfe, 0x7b, 0x00, 0x7d, 0x00]);
  files.set(path.path, text);
  await expect(SlideDocument.open(path, text, storage, projectFormat(assets))).rejects.toThrow("not UTF-8");
});
