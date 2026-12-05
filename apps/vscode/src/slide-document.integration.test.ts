import { randomBytes } from "node:crypto";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import type { CancellationToken, Uri } from "vscode";
import { MAX_BACKUP_BYTES } from "./document-backup.ts";
import {
  archiveFormat,
  checkFileSize,
  encodeArchive,
  FileSizeError,
  limitSavedFile,
  MAX_DOCUMENT_FILE_BYTES,
  MAX_SYNCED_TEXT_BYTES,
  opensWithoutFile,
  textTabCounts,
} from "./document-format.ts";
import { SlideDocument, type SlideEdit } from "./slide-document.ts";

const uri = (path: string) => ({ path, toString: () => path }) as Uri;
async function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const path = uri("/document.ptica");
  const bytes = saveDocument(deck, {});
  const files = new Map([[path.toString(), bytes]]);
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.toString())!),
    exists: vi.fn(async (key: Uri) => files.has(key.toString())),
    write: vi.fn(async (key: Uri, value: Uint8Array) => {
      files.set(key.toString(), value);
    }),
    remove: vi.fn(async (key: Uri) => {
      files.delete(key.toString());
    }),
  };
  const doc = await SlideDocument.open(path, bytes, storage, archiveFormat());
  const edits: SlideEdit[] = [];
  doc.onEdit = (edit) => edits.push(edit);
  const changed = (notes: string) => ({ ...doc.data.deck, slides: doc.data.deck.slides.map((s) => ({ ...s, notes })) });
  return { doc, files, storage, edits, changed, bytes, path };
}

it("writes no archive or image files while editing, and supports VS Code's undo, redo and save", async () => {
  const { doc, storage, edits, changed, files, path } = await setup();
  doc.edit(changed("編集"), {});
  expect(storage.write).not.toHaveBeenCalled();
  expect(doc.isDirty).toBe(true);
  edits[0]!.undo();
  expect(doc.isDirty).toBe(false);
  expect(doc.data.deck.slides[0]!.notes).toBe("");
  edits[0]!.redo();
  await doc.save();
  expect(doc.isDirty).toBe(false);
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("編集");
  edits[0]!.undo();
  expect(doc.isDirty).toBe(true);
  edits[0]!.redo();
  expect(doc.isDirty).toBe(false);
});

it("keeps added images through undo and redo, and restores them from the saved file", async () => {
  const { doc, edits, files, path } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides[0]!.elements.push(createImage("img", "photo", createFrame(0, 0, 100, 100)));
  const image = new Uint8Array([1, 2, 3]);
  doc.edit(deck, { photo: image });
  edits[0]!.undo();
  expect(doc.data.deck.assets).toHaveLength(0);
  edits[0]!.redo();
  expect(doc.data.images.photo).toBe(image);
  await doc.save();
  expect(loadDocument(files.get(path.toString())!)).toEqual(doc.data);
});

it("reports a change on disk after an open only when the file changed since the history or the backup", async () => {
  const { doc, storage, files, path, changed, bytes } = await setup();
  doc.edit(changed("unsaved edit"), {});
  const history = doc.captureHistory();
  const backup = await doc.backup(uri("/backup"));
  // The extension reads the file again after it replays the history of a document with such a change.
  expect((await SlideDocument.open(path, bytes, storage, archiveFormat(), { history })).changedOnDisk).toBe(false);
  expect((await SlideDocument.open(path, bytes, storage, archiveFormat(), { backup: files.get(backup.id)! })).changedOnDisk).toBe(false);
  const pulled = saveDocument(changed("from Git"), {});
  expect((await SlideDocument.open(path, pulled, storage, archiveFormat(), { history })).changedOnDisk).toBe(true);
});

it("restores an unsaved document from its backup without writing the file", async () => {
  const { doc, changed, files, storage, path, bytes } = await setup();
  doc.edit(changed("未保存"), {});
  const destination = uri("/backup");
  const backup = await doc.backup(destination);
  expect(files.get(path.toString())).toBe(bytes);
  const restored = await SlideDocument.open(path, bytes, storage, archiveFormat(), { backup: files.get(backup.id)! });
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.slides[0]!.notes).toBe("未保存");
  await restored.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("未保存");
  backup.delete();
  expect(storage.remove).toHaveBeenCalledWith(destination);
});

it("stays unsaved when a save fails or is canceled, and keeps the open version when the file cannot be read", async () => {
  const { doc, changed, storage, files, path } = await setup();
  doc.edit(changed("保持"), {});
  storage.write.mockRejectedValueOnce(new Error("書込失敗"));
  await expect(doc.save()).rejects.toThrow("書込失敗");
  expect(doc.isDirty).toBe(true);
  await expect(doc.save({ isCancellationRequested: true } as CancellationToken)).rejects.toThrow("canceled");
  const before = doc.data;
  files.set(path.toString(), new Uint8Array([0]));
  await expect(doc.revert()).rejects.toThrow();
  expect(doc.data).toBe(before);
  expect(doc.isDirty).toBe(true);
});

it("does not silently overwrite a change made elsewhere, and can save as another file or revert", async () => {
  const { doc, changed, storage, files, path } = await setup();
  const external = saveDocument(changed("外部"), {});
  doc.edit(changed("画面"), {});
  files.set(path.toString(), external);
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(storage.write).not.toHaveBeenCalled();
  const target = uri("/別名.ptica");
  await doc.saveAs(target);
  expect(loadDocument(files.get(target.toString())!).deck.slides[0]!.notes).toBe("画面");
  expect(files.get(path.toString())).toBe(external);
  await expect(doc.saveAs(uri("/wrong.json"))).rejects.toThrow(".ptica file");
  doc.onRestore = vi.fn();
  await doc.revert();
  expect(doc.onRestore).toHaveBeenCalledWith(doc.data);
  expect(doc.isDirty).toBe(false);
  expect(doc.data.deck.slides[0]!.notes).toBe("外部");
});

it("writes edits made during a save before the save finishes, because VS Code counts them as saved", async () => {
  const { doc, changed, storage, files, path, edits } = await setup();
  doc.edit(changed("before the save"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  doc.edit(changed("during the save"), {});
  finish();
  await saving;
  expect(doc.isDirty).toBe(false);
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("during the save");
  expect(storage.write).toHaveBeenCalledTimes(2);
  // The save point is at the last edit, as on VS Code's stack.
  edits[1]!.undo();
  expect(doc.isDirty).toBe(true);
  edits[1]!.redo();
  expect(doc.isDirty).toBe(false);
});

it("checks the files that each pass of a save uses, since undo during a write can return to a version that uses changed ones", async () => {
  const { files, path, storage, changed } = await setup();
  // The format reports a changed file for the version that still uses it.
  const format = {
    ...archiveFormat(),
    changed: vi.fn(
      async (_uri: Uri, data: { deck: { slides: { notes?: string }[] } }) => data.deck.slides[0]!.notes === "uses a changed file",
    ),
  };
  const bytes = files.get(path.toString())!;
  const doc = await SlideDocument.open(path, bytes, storage, format);
  doc.edit(changed("first pass"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  doc.edit(changed("uses a changed file"), {});
  finish();
  await expect(saving).rejects.toThrow("A file that the document uses changed externally");
  // The first pass is written back, where VS Code keeps its save point.
  expect(files.get(path.toString())).toBe(bytes);
  expect(doc.isDirty).toBe(true);
});

it("keeps the edits at VS Code's save point after a failed revert, so that undo and redo after a save follow VS Code", async () => {
  const { doc, changed, storage, files, path, edits } = await setup();
  doc.edit(changed("1"), {});
  await doc.save();
  doc.edit(changed("2"), {});
  doc.edit(changed("3"), {});
  // VS Code returns to its save point after edit 1 and drops edits 2 and 3, and the file cannot be read.
  storage.read.mockRejectedValueOnce(new Error("EBUSY"));
  await expect(doc.revert()).rejects.toThrow("EBUSY");
  doc.keepEditsAtSavePoint();
  const notes = () => doc.data.deck.slides[0]!.notes;
  expect(notes()).toBe("3");
  expect(doc.isDirty).toBe(true);
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("3");
  expect(doc.isDirty).toBe(false);
  // VS Code's stack holds edit 1 alone, with its save point after it.
  edits[0]!.undo();
  expect(notes()).not.toBe("3");
  expect(doc.isDirty).toBe(true);
  edits[0]!.redo();
  expect(notes()).toBe("3");
  expect(doc.isDirty).toBe(false);
  // The edits that VS Code dropped change nothing.
  edits[2]!.undo();
  expect(notes()).toBe("3");
});

it("writes the file back when a later pass of a save fails, because VS Code keeps its save point", async () => {
  const { doc, changed, storage, files, path, bytes, edits } = await setup();
  doc.edit(changed("first pass"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  storage.write.mockRejectedValueOnce(new Error("disk full"));
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  doc.edit(changed("second pass"), {});
  finish();
  await expect(saving).rejects.toThrow("disk full");
  expect(files.get(path.toString())).toBe(bytes);
  expect(doc.isDirty).toBe(true);
  edits[1]!.undo();
  edits[0]!.undo();
  expect(doc.isDirty).toBe(false);
  // The file holds the saved version, so a later save does not report a change on disk.
  edits[0]!.redo();
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("first pass");
});

it("removes the file again when a later pass of a save fails for a file that was not there", async () => {
  const { doc, changed, storage, files, path } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  files.delete(path.toString());
  const restored = await SlideDocument.open(path, new Uint8Array(), storage, archiveFormat(), { backup: files.get("/backup")! });
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  storage.write.mockRejectedValueOnce(new Error("disk full"));
  const saving = restored.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  restored.edit(changed("second pass"), {});
  finish();
  await expect(saving).rejects.toThrow("disk full");
  // No empty file is left.
  expect(files.has(path.toString())).toBe(false);
  await restored.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("second pass");
});

it("reads the file once undo returns to the save point when a failed save could not write it back", async () => {
  const { doc, changed, storage, files, path, edits } = await setup();
  doc.edit(changed("first pass"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  storage.write.mockRejectedValueOnce(new Error("disk full"));
  storage.write.mockRejectedValueOnce(new Error("disk full"));
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  doc.edit(changed("second pass"), {});
  finish();
  await expect(saving).rejects.toThrow("disk full");
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("first pass");
  const onChangedOnDisk = vi.fn();
  doc.onChangedOnDisk = onChangedOnDisk;
  edits[1]!.undo();
  edits[0]!.undo();
  expect(onChangedOnDisk).toHaveBeenCalledTimes(1);
  await expect(doc.save()).rejects.toThrow("changed externally");
});

it("writes the file again when it was deleted on disk", async () => {
  const { doc, changed, files, path } = await setup();
  doc.edit(changed("kept"), {});
  files.delete(path.toString());
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("kept");
  expect(doc.isDirty).toBe(false);
});

const withImage = (size: number) => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "big", kind: "image", uri: "asset:big", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", [createImage("i", "big", createFrame(0, 0, 100, 100))]));
  return { deck, images: { big: new Uint8Array(size).fill(7) } };
};

// Computes the CRC of a 100 MiB image. The timeout only detects a hang.
const LARGE_TEST_TIMEOUT = 60_000;
it(
  "opens a document over 100 MiB, and restores it from a backup",
  async () => {
    const { deck, images } = withImage(101 * 1024 * 1024);
    const bytes = saveDocument(deck, images);
    const storage = { read: vi.fn(), exists: vi.fn(), write: vi.fn(), remove: vi.fn() };
    const doc = await SlideDocument.open(uri("/large.ptica"), bytes, storage, archiveFormat(), { backup: bytes });
    expect(doc.data.images.big!.length).toBe(images.big.length);
  },
  LARGE_TEST_TIMEOUT,
);

it("fails to save a document over the size limit and leaves the file unchanged", async () => {
  const small = withImage(100);
  const path = uri("/document.ptica");
  const bytes = saveDocument(small.deck, small.images);
  const files = new Map([[path.toString(), bytes]]);
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.toString())!),
    exists: vi.fn(async (key: Uri) => files.has(key.toString())),
    write: vi.fn(async (key: Uri, value: Uint8Array) => {
      files.set(key.toString(), value);
    }),
    remove: vi.fn(),
  };
  const doc = await SlideDocument.open(path, bytes, storage, archiveFormat(4000));
  doc.edit(small.deck, { big: new Uint8Array(5000).fill(1) });
  await expect(doc.save()).rejects.toThrow("Cannot save");
  await expect(doc.saveAs(uri("/other.ptica"))).rejects.toThrow("Cannot save");
  expect(storage.write).not.toHaveBeenCalled();
  expect(files.get(path.toString())).toBe(bytes);
  expect(doc.isDirty).toBe(true);
});

it("hands the unsaved content, the save point and the undo history to the renamed document without writing the file", async () => {
  const { doc, storage, files, path, changed } = await setup();
  doc.edit(changed("saved edit"), {});
  await doc.save();
  doc.edit(changed("unsaved edit"), {});
  const history = doc.captureHistory();
  const target = uri("/renamed.ptica");
  const disk = files.get(path.toString())!;
  files.set(target.toString(), disk);
  const renamed = await SlideDocument.open(target, disk, storage, archiveFormat(), { history });
  expect(renamed.data.deck.slides[0]!.notes).toBe("unsaved edit");
  expect(renamed.isDirty).toBe(true);
  const last = renamed.historyEdit(history, 2)!;
  last.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("saved edit");
  expect(renamed.isDirty).toBe(false);
  renamed.historyEdit(history, 1)!.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("");
  expect(renamed.isDirty).toBe(true);
  // The history holds its saved version, so the extension reports no edit before its first version, as VS Code's stack
  // had none. Such an edit would return to the saved version where VS Code has no save point.
  expect(SlideDocument.historyStart(history)).toBe(1);
  renamed.historyEdit(history, 0)!.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("");
  expect(renamed.isDirty).toBe(true);
  renamed.historyEdit(history, 1)!.redo();
  last.redo();
  expect(renamed.data.deck).toEqual(doc.data.deck);
  expect(files.get(target.toString())).toBe(disk);
  expect(renamed.captureHistory().states).toEqual(history.states);
  files.set(target.toString(), new Uint8Array([1]));
  await expect(renamed.save()).rejects.toThrow("changed externally");
});

it("hands over the history up to the current version, without the undone edits or the saved version", async () => {
  const { doc, edits, changed, storage, files, path } = await setup();
  doc.edit(changed("保存する編集"), {});
  await doc.save();
  edits[0]!.undo();
  const history = doc.captureHistory();
  expect(history.states).toHaveLength(1);
  expect(history.saved!.deck.slides[0]!.notes).toBe("保存する編集");
  const next = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), { history });
  expect(next.data.deck.slides[0]!.notes).toBe("");
  expect(next.isDirty).toBe(true);
  next.historyEdit(history, 0)!.undo();
  expect(next.isDirty).toBe(false);
  const again = next.captureHistory();
  expect(again.states).toHaveLength(1);
  expect(again.states[0]).toBe(again.saved);
});

it("reads a file changed on disk while the document has no unsaved edits", async () => {
  const { doc, changed, files, path, storage } = await setup();
  const restored = vi.fn();
  doc.onRestore = restored;
  await doc.reload();
  expect(restored).not.toHaveBeenCalled();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  expect(restored).toHaveBeenCalledWith(doc.data);
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  // Saving afterwards does not report a change on disk.
  doc.edit(changed("edited"), {});
  await doc.save();
  expect(storage.write).toHaveBeenCalledTimes(1);
});

it("keeps unsaved edits, and the open version when the changed file cannot be read", async () => {
  const { doc, changed, files, path } = await setup();
  doc.edit(changed("unsaved"), {});
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  expect(doc.data.deck.slides[0]!.notes).toBe("unsaved");
  await expect(doc.save()).rejects.toThrow("changed externally");

  const broken = await setup();
  const before = broken.doc.data;
  broken.files.set(broken.path.toString(), new Uint8Array([0]));
  await expect(broken.doc.reload()).rejects.toThrow();
  expect(broken.doc.data).toBe(before);
  expect(broken.doc.isDirty).toBe(false);
});

it("does not read its own save as a change on disk", async () => {
  const { doc, changed, storage } = await setup();
  const restored = vi.fn();
  doc.onRestore = restored;
  doc.edit(changed("saved"), {});
  // A file watcher reports the write while the save is still running.
  const saving = doc.save();
  const reloading = doc.reload();
  await Promise.all([saving, reloading]);
  expect(restored).not.toHaveBeenCalled();
  expect(doc.data.deck.slides[0]!.notes).toBe("saved");
  expect(doc.isDirty).toBe(false);
  expect(storage.write).toHaveBeenCalledTimes(1);
});

it("keeps undo and redo of earlier edits consistent after reading a changed file", async () => {
  const { doc, edits, changed, files, path, storage } = await setup();
  doc.edit(changed("first"), {});
  doc.edit(changed("second"), {});
  await doc.save();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  // VS Code still holds the two edits. Undo goes back to the earlier version, and redo returns to the file's version.
  edits[1]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("first");
  expect(doc.isDirty).toBe(true);
  edits[1]!.redo();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  // A rename after the reload hands over the versions at the positions of VS Code's stack.
  edits[1]!.undo();
  const history = doc.captureHistory();
  expect(history.states.map((state) => state.deck.slides[0]!.notes)).toEqual(["", "first"]);
  const renamed = await SlideDocument.open(uri("/renamed.ptica"), files.get(path.toString())!, storage, archiveFormat(), { history });
  expect(renamed.data.deck.slides[0]!.notes).toBe("first");
  renamed.historyEdit(history, 1)!.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("");
});

it("leaves the history unchanged when the session rejects the changed file", async () => {
  const { doc, edits, changed, files, path } = await setup();
  doc.edit(changed("first"), {});
  doc.edit(changed("second"), {});
  await doc.save();
  const before = doc.captureHistory();
  doc.onRestore = () => {
    throw new Error("rejected");
  };
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await expect(doc.reload()).rejects.toThrow("rejected");
  doc.onRestore = () => {};
  expect(doc.captureHistory()).toEqual(before);
  expect(doc.isDirty).toBe(false);
  // The change on disk is still reported.
  await expect(doc.save()).rejects.toThrow("changed externally");
  edits[1]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("first");
});

it("reverts to the save point of VS Code's stack and keeps the edits before it", async () => {
  const { doc, edits, changed, files, path } = await setup();
  doc.edit(changed("saved"), {});
  await doc.save();
  doc.edit(changed("unsaved"), {});
  files.set(path.toString(), saveDocument(changed("reverted"), {}));
  await doc.revert();
  expect(doc.data.deck.slides[0]!.notes).toBe("reverted");
  expect(doc.isDirty).toBe(false);
  // VS Code drops the edit after the save point and keeps the one before it.
  edits[0]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("");
  edits[0]!.redo();
  expect(doc.data.deck.slides[0]!.notes).toBe("reverted");
  expect(doc.isDirty).toBe(false);
  expect(doc.captureHistory().states.map((state) => state.deck.slides[0]!.notes)).toEqual(["", "reverted"]);
});

it("stops earlier edits from changing the document after a revert whose save point was dropped", async () => {
  const { doc, edits, changed, files, path } = await setup();
  doc.edit(changed("saved"), {});
  await doc.save();
  edits[0]!.undo();
  doc.edit(changed("other branch"), {});
  files.set(path.toString(), saveDocument(changed("reverted"), {}));
  await doc.revert();
  edits[0]!.undo();
  edits[1]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("reverted");
  expect(doc.captureHistory().states).toHaveLength(1);
});

it("reads a change on disk once undo returns to the saved version", async () => {
  const { doc, edits, changed, files, path } = await setup();
  doc.edit(changed("unsaved"), {});
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  expect(doc.data.deck.slides[0]!.notes).toBe("unsaved");
  const changedOnDisk = vi.fn();
  doc.onChangedOnDisk = changedOnDisk;
  edits[0]!.undo();
  expect(changedOnDisk).toHaveBeenCalledOnce();
  await doc.reload();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  // The unsaved edit stays for redo.
  edits[0]!.redo();
  expect(doc.data.deck.slides[0]!.notes).toBe("unsaved");
  await expect(doc.save()).rejects.toThrow("changed externally");
});

it("reports a save of a backup made before the file changed on disk, as a text editor does", async () => {
  const { doc, changed, files, path, storage } = await setup();
  const original = files.get(path.toString())!;
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  // A backup of the file as it is saves.
  const same = await SlideDocument.open(path, original, storage, archiveFormat(), { backup: files.get("/backup")! });
  await same.save();
  // A pull while VS Code was closed.
  const pulled = saveDocument(changed("from Git"), {});
  files.set(path.toString(), pulled);
  const restored = await SlideDocument.open(path, pulled, storage, archiveFormat(), { backup: files.get("/backup")! });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  await expect(restored.save()).rejects.toThrow("changed externally");
  // Its next backup and the history of a rename keep the report.
  await restored.backup(uri("/backup2"));
  const again = await SlideDocument.open(path, pulled, storage, archiveFormat(), { backup: files.get("/backup2")! });
  await expect(again.save()).rejects.toThrow("changed externally");
  const renamed = await SlideDocument.open(uri("/renamed.ptica"), pulled, storage, archiveFormat(), {
    history: restored.captureHistory(),
  });
  files.set("/renamed.ptica", pulled);
  await expect(renamed.save()).rejects.toThrow("changed externally");
  // A file that is gone is written again.
  files.delete(path.toString());
  const gone = await SlideDocument.open(path, new Uint8Array(), storage, archiveFormat(), { backup: files.get("/backup")! });
  await gone.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("unsaved");
});

it("refuses a backup whose images are over the limit before it builds the backup", async () => {
  const { files, path, storage } = await setup();
  const format = { ...archiveFormat(), backup: vi.fn(async () => new Uint8Array([1])) };
  const doc = await SlideDocument.open(path, files.get(path.toString())!, storage, format);
  const deck = structuredClone(doc.data.deck);
  deck.assets.push({ id: "large", kind: "image", uri: "asset:large", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  // The check reads only the length, so the test needs no gigabyte of memory.
  doc.edit(deck, { large: { length: MAX_BACKUP_BYTES + 1 } as Uint8Array });
  await expect(doc.backup(uri("/backup"))).rejects.toThrow("too large to back up");
  expect(format.backup).not.toHaveBeenCalled();
  expect(files.has("/backup")).toBe(false);
});

it("finds no image for an asset ID that names a member of objects", async () => {
  const { doc } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.assets.push({ id: "constructor", kind: "image", uri: "asset:constructor", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  expect(() => doc.edit(deck, {})).toThrow("Image data not found: constructor");
  const image = new Uint8Array([1]);
  doc.edit(deck, { constructor: image });
  expect(doc.data.images.constructor).toBe(image);
  expect(Object.getPrototypeOf(doc.data.images)).toBeNull();
});

it("counts a text tab of a .ptica file whose text VS Code may not pass to extensions", () => {
  expect(textTabCounts({ extension: ".ptica.json", fileSize: 1 }, false)).toBe(true);
  // A binary file without text has nothing to save.
  expect(textTabCounts({ extension: ".ptica", fileSize: 1 }, false)).toBe(false);
  expect(textTabCounts({ extension: ".ptica", fileSize: 1 }, true)).toBe(true);
  expect(textTabCounts({ extension: ".ptica", fileSize: MAX_SYNCED_TEXT_BYTES + 1 }, false)).toBe(true);
});

it("backs up a save that is writing the file with the file it writes", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("saved"), {});
  const write = storage.write.getMockImplementation()!;
  let finish: (() => void) | undefined;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    await write(key, value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  const backingUp = doc.backup(uri("/backup"));
  await new Promise((resolve) => setTimeout(resolve, 10));
  finish!();
  await saving;
  await backingUp;
  // VS Code exited before it deleted the backup of the saved document.
  const restored = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  expect(restored.data.deck.slides[0]!.notes).toBe("saved");
  restored.edit(changed("after"), {});
  await restored.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("after");
});

it("opens a backup or a renamed document's history when the file cannot be read", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  const backup = await doc.backup(uri("/backup"));
  const broken = new Uint8Array([0]);
  const restored = await SlideDocument.open(path, broken, storage, archiveFormat(), { backup: files.get(backup.id)! });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  expect(restored.isDirty).toBe(true);
  await expect(SlideDocument.open(path, broken, storage, archiveFormat())).rejects.toThrow();
  const history = doc.captureHistory();
  const load = vi.fn(async () => {
    throw new Error("not read");
  });
  const renamed = await SlideDocument.open(uri("/moved/document.ptica"), broken, storage, { ...archiveFormat(), load }, { history });
  expect(load).not.toHaveBeenCalled();
  expect(renamed.data).toBe(doc.data);
  expect(renamed.isDirty).toBe(true);
});

it("keeps the versions that redo returns to when it reads a changed file, and reports a save of them as a change on disk", async () => {
  const { doc, edits, changed, files, path } = await setup();
  await doc.save();
  doc.edit(changed("edited"), {});
  edits[0]!.undo();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  const dirty: boolean[] = [];
  doc.onRestore = () => dirty.push(doc.isDirty);
  await doc.reload();
  expect(dirty).toEqual([false]);
  // Redo brings back the edit, which was made from the content before the change on disk, so a save would undo the
  // change. An edit after it is made from that content too. Save As keeps them.
  edits[0]!.redo();
  expect(doc.data.deck.slides[0]!.notes).toBe("edited");
  expect(doc.isDirty).toBe(true);
  await expect(doc.save()).rejects.toThrow("changed externally");
  doc.edit(changed("more"), {});
  await expect(doc.save()).rejects.toThrow("changed externally");
  await doc.saveAs(uri("/copy.ptica"));
  expect(loadDocument(files.get("/copy.ptica")!).deck.slides[0]!.notes).toBe("more");
  edits[1]!.undo();
  edits[0]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  // An edit from the file's version saves.
  doc.edit(changed("after Git"), {});
  await doc.save();
});

it("reports a save of a version from before a change on disk that undo returns to", async () => {
  const { doc, edits, changed, files, path } = await setup();
  doc.edit(changed("first"), {});
  await doc.save();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  // Undo returns to the version before the edit, which was made from the content before the change on disk.
  edits[0]!.undo();
  expect(doc.data.deck.slides[0]!.notes).toBe("");
  await expect(doc.save()).rejects.toThrow("changed externally");
  edits[0]!.redo();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  await doc.save();
});

it("reports a save of a version before a revert to a changed file, and saves one before a revert to the same file", async () => {
  const changedFile = await setup();
  changedFile.doc.edit(changedFile.changed("saved"), {});
  await changedFile.doc.save();
  changedFile.doc.edit(changedFile.changed("unsaved"), {});
  changedFile.files.set(changedFile.path.toString(), saveDocument(changedFile.changed("from Git"), {}));
  await changedFile.doc.revert();
  changedFile.edits[0]!.undo();
  expect(changedFile.doc.data.deck.slides[0]!.notes).toBe("");
  await expect(changedFile.doc.save()).rejects.toThrow("changed externally");
  const sameFile = await setup();
  sameFile.doc.edit(sameFile.changed("saved"), {});
  await sameFile.doc.save();
  sameFile.doc.edit(sameFile.changed("unsaved"), {});
  await sameFile.doc.revert();
  sameFile.edits[0]!.undo();
  await sameFile.doc.save();
  expect(loadDocument(sameFile.files.get(sameFile.path.toString())!).deck.slides[0]!.notes).toBe("");
});

it("writes no file at the old path of a rename, which would show that the rename did not happen", async () => {
  const { doc, changed, files, path } = await setup();
  doc.edit(changed("unsaved"), {});
  const target = uri("/renamed.ptica");
  await doc.captureSettledHistory(target);
  files.set(target.toString(), files.get(path.toString())!);
  files.delete(path.toString());
  expect(await doc.moved()).toBe(true);
  await expect(doc.save()).rejects.toThrow("renamed");
  expect(files.has(path.toString())).toBe(false);
});

it("writes the file again when it is deleted after a rename that failed", async () => {
  const { doc, changed, files, path } = await setup();
  doc.edit(changed("unsaved"), {});
  // The rename failed, so no file is at the new path, and the extension was not told.
  await doc.captureSettledHistory(uri("/renamed.ptica"));
  files.delete(path.toString());
  expect(await doc.moved()).toBe(false);
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("unsaved");
});

it("checks the files that changed with a later read when a read fails before it checked them", async () => {
  const { files, path, storage, changed } = await setup();
  const image = uri("/assets/image.bin");
  const checked: string[][] = [];
  let failures = 1;
  const format = {
    ...archiveFormat(),
    changed: vi.fn(async (_uri: Uri, _data: unknown, changedFiles?: readonly Uri[]) => {
      checked.push((changedFiles ?? []).map(String));
      if (failures-- > 0) throw new Error("EBUSY");
      return true;
    }),
  };
  const doc = await SlideDocument.open(path, files.get(path.toString())!, storage, format);
  await expect(doc.reload(undefined, [image])).rejects.toThrow("EBUSY");
  // The retry of the extension passes no files.
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await doc.reload();
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  // The read checks the files again after it asked the view for its edits, without the ones it checked.
  expect(checked).toEqual([["/assets/image.bin"], ["/assets/image.bin"], []]);
});

it("opens a backup without its file only when the file is gone or too large, and a history always", () => {
  const busy = new Error("EBUSY");
  expect(opensWithoutFile(busy, { history: false, backup: true, missing: false })).toBe(false);
  expect(opensWithoutFile(busy, { history: false, backup: true, missing: true })).toBe(true);
  expect(opensWithoutFile(new FileSizeError("too large"), { history: false, backup: true, missing: false })).toBe(true);
  expect(opensWithoutFile(busy, { history: true, backup: false, missing: false })).toBe(true);
  expect(opensWithoutFile(busy, { history: false, backup: false, missing: true })).toBe(false);
  expect(() => checkFileSize(3, 2)).toThrow(FileSizeError);
});

it("keeps VS Code's save point after a revert of a document that was never saved", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  files.delete(path.toString());
  const restored = await SlideDocument.open(path, new Uint8Array(), storage, archiveFormat(), {
    backup: async () => files.get("/backup")!,
  });
  const dropped = vi.fn();
  restored.onSavePointDropped = dropped;
  const edits: SlideEdit[] = [];
  restored.onEdit = (edit) => edits.push(edit);
  // The file comes back, and a revert reads it. VS Code reverts to its save point before all its edits, so undo of a
  // later edit returns to it.
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await restored.revert();
  restored.edit(changed("later"), {});
  expect(dropped).not.toHaveBeenCalled();
  edits[0]!.undo();
  expect(restored.data.deck.slides[0]!.notes).toBe("from Git");
  expect(restored.isDirty).toBe(false);
});

it("returns to the saved version of a renamed document after a later save", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("saved"), {});
  await doc.save();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  // The history of a document restored from a backup does not hold its saved version, which comes before it.
  const restored = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  restored.edit(changed("later"), {});
  const history = restored.captureHistory();
  expect(SlideDocument.historyStart(history)).toBe(0);
  const renamed = await SlideDocument.open(uri("/renamed.ptica"), files.get(path.toString())!, storage, archiveFormat(), { history });
  files.set("/renamed.ptica", files.get(path.toString())!);
  await renamed.save();
  for (const index of [1, 0]) renamed.historyEdit(history, index)!.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("saved");
  expect(renamed.isDirty).toBe(true);
});

it("lets edits on their way reach the document before it reads a changed file, and waits when asked", async () => {
  const { doc, changed, files, path } = await setup();
  const prepare = vi.fn(async () => true);
  // A file that has the saved bytes is not a change.
  await doc.reload(prepare);
  expect(prepare).not.toHaveBeenCalled();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  expect(await doc.reload(async () => false)).toBe(false);
  expect(doc.data.deck.slides[0]!.notes).not.toBe("from Git");
  expect(
    await doc.reload(async () => {
      doc.edit(changed("typed"), {});
      return true;
    }),
  ).toBe(true);
  expect(doc.data.deck.slides[0]!.notes).toBe("typed");
  expect(doc.isDirty).toBe(true);
});

it("does not hold up a save while it waits for edits on their way, and checks the file again after them", async () => {
  const { doc, changed, files, path } = await setup();
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  let answer!: (ready: boolean) => void;
  const reloading = doc.reload(
    () =>
      new Promise<boolean>((resolve) => {
        answer = resolve;
      }),
  );
  await vi.waitFor(() => expect(answer).toBeDefined());
  doc.edit(changed("typed"), {});
  await expect(doc.save()).rejects.toThrow("changed externally");
  answer(true);
  expect(await reloading).toBe(true);
  // The edit made the document unsaved, so the file is read once undo returns to the saved version.
  expect(doc.data.deck.slides[0]!.notes).toBe("typed");
  expect(doc.isDirty).toBe(true);
});

it("takes the history of a renamed document after a save that has started", async () => {
  const { doc, changed, storage, files, path } = await setup();
  doc.edit(changed("saving"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  const capturing = doc.captureSettledHistory();
  finish();
  await saving;
  const history = await capturing;
  expect(history.disk).toBe(files.get(path.toString()));
  expect(history.saved).toBe(doc.data);
});

it("leaves a document as it is when its file is deleted on disk", async () => {
  const { doc, changed, files, path } = await setup();
  const before = doc.data;
  files.delete(path.toString());
  expect(await doc.reload()).toBe(true);
  expect(doc.data).toBe(before);
  doc.edit(changed("after the delete"), {});
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("after the delete");
});

it("reports an edit that drops the save point, which VS Code keeps at its position", async () => {
  const { doc, changed, edits } = await setup();
  const dropped = vi.fn();
  doc.onSavePointDropped = dropped;
  doc.edit(changed("A"), {});
  doc.edit(changed("B"), {});
  await doc.save();
  edits[1]!.undo();
  edits[0]!.undo();
  doc.edit(changed("C"), {});
  expect(dropped).toHaveBeenCalledTimes(1);
  // VS Code is at the position of its old save point after this edit, but the document has unsaved edits.
  doc.edit(changed("D"), {});
  expect(doc.isDirty).toBe(true);
  expect(dropped).toHaveBeenCalledTimes(1);
  // An edit after the save point keeps it.
  await doc.save();
  doc.edit(changed("E"), {});
  expect(dropped).toHaveBeenCalledTimes(1);
});

it("reports each edit after a revert to a dropped save point until a save", async () => {
  const { doc, changed, edits } = await setup();
  const dropped = vi.fn();
  doc.onSavePointDropped = dropped;
  doc.edit(changed("A"), {});
  doc.edit(changed("B"), {});
  await doc.save();
  edits[1]!.undo();
  edits[0]!.undo();
  doc.edit(changed("C"), {});
  doc.edit(changed("D"), {});
  await doc.revert();
  expect(doc.isDirty).toBe(false);
  dropped.mockClear();
  // VS Code keeps C and D before its save point. Undo of D changes nothing in the document, and the next edit brings VS
  // Code back to its save point.
  edits[3]!.undo();
  doc.edit(changed("F"), {});
  expect(doc.isDirty).toBe(true);
  expect(dropped).toHaveBeenCalledTimes(1);
  doc.edit(changed("G"), {});
  expect(dropped).toHaveBeenCalledTimes(2);
  await doc.save();
  doc.edit(changed("H"), {});
  expect(dropped).toHaveBeenCalledTimes(2);
});

it("does not back up unsaved edits larger than a backup that opens again", async () => {
  const { doc, changed, storage, files } = await setup();
  // Only the length of the backup is read before it is written.
  const large = { length: MAX_BACKUP_BYTES + 1 } as Uint8Array;
  const format = { ...archiveFormat(), backup: async () => large };
  const huge = await SlideDocument.open(uri("/huge.ptica"), saveDocument(doc.data.deck, {}), storage, format);
  huge.edit(changed("unsaved"), {});
  await expect(huge.backup(uri("/huge-backup"))).rejects.toThrow("too large to back up");
  expect(files.has("/huge-backup")).toBe(false);
});

it("reads files up to the limit of their format", async () => {
  const { doc, storage, files } = await setup();
  await doc.reload();
  expect(storage.read).toHaveBeenLastCalledWith(expect.anything(), MAX_DOCUMENT_FILE_BYTES);
  const limited = limitSavedFile(archiveFormat(), 2000);
  const bytes = saveDocument(doc.data.deck, {});
  files.set("/small.ptica", bytes);
  const small = await SlideDocument.open(uri("/small.ptica"), bytes, storage, limited);
  storage.read.mockClear();
  await small.reload();
  expect(storage.read).toHaveBeenLastCalledWith(expect.anything(), 2000);
});

it("opens a backup of a file deleted on disk, and saves the file again", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  files.delete(path.toString());
  const restored = await SlideDocument.open(path, new Uint8Array(), storage, archiveFormat(), {
    backup: async () => files.get("/backup")!,
  });
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  expect(restored.isDirty).toBe(true);
  await restored.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("unsaved");
});

it("opens the file when reading its backup fails, and reports it", async () => {
  const { path, storage, bytes } = await setup();
  const report = vi.fn();
  const restored = await SlideDocument.open(path, bytes, storage, archiveFormat(), {
    backup: async () => {
      throw new Error("Document files must be at most 1024 MiB.");
    },
    report,
  });
  expect(restored.isDirty).toBe(false);
  expect(String(report.mock.calls[0]![0])).toContain("at most 1024 MiB");
});

it("stops the edit from the saved version before a backup from changing the document after a revert", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("restored"), {});
  await doc.backup(uri("/backup"));
  const restored = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  const history = restored.captureHistory();
  const restore = restored.historyEdit(history, 0)!;
  const edits: SlideEdit[] = [];
  restored.onEdit = (edit) => edits.push(edit);
  restored.edit(changed("saved later"), {});
  await restored.save();
  edits[0]!.undo();
  // A later edit drops the save point, and revert reads the file.
  restored.edit(changed("after the save"), {});
  await restored.revert();
  expect(restored.data.deck.slides[0]!.notes).toBe("saved later");
  edits[1]!.undo();
  restore.undo();
  expect(restored.data.deck.slides[0]!.notes).toBe("saved later");
  expect(restored.isDirty).toBe(false);
});

it("does not save a file larger than the extension opens", async () => {
  const { files, storage, path } = await setup();
  const { deck, images } = withImage(3000);
  const bytes = saveDocument(deck, images);
  files.set(path.toString(), bytes);
  const doc = await SlideDocument.open(path, bytes, storage, limitSavedFile(archiveFormat(), 2000));
  doc.edit(structuredClone(deck), images);
  await expect(doc.save()).rejects.toThrow("Document files must be at most 2000 bytes.");
  expect(files.get(path.toString())).toBe(bytes);
  expect(doc.isDirty).toBe(true);
});

it("reads a changed file when an edit made during the read was undone", async () => {
  const { files, path, storage, changed } = await setup();
  let loading: (() => void) | undefined;
  let paused = false;
  const format = {
    ...archiveFormat(),
    load: async (_uri: Uri, bytes: Uint8Array) => {
      if (paused)
        await new Promise<void>((resolve) => {
          loading = resolve;
        });
      return loadDocument(bytes);
    },
  };
  const doc = await SlideDocument.open(path, files.get(path.toString())!, storage, format);
  const edits: SlideEdit[] = [];
  doc.onEdit = (edit) => edits.push(edit);
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  paused = true;
  const reading = doc.reload();
  await vi.waitFor(() => expect(loading).toBeDefined());
  doc.edit(changed("typed"), {});
  edits[0]!.undo();
  loading!();
  await reading;
  expect(doc.data.deck.slides[0]!.notes).toBe("from Git");
  expect(doc.isDirty).toBe(false);
});

it("reads a changed file at the saved version before a backup's first version, and keeps the history whole", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  const restored = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  const restore = restored.historyEdit(restored.captureHistory(), 0)!;
  // Undo returns to the saved version before the first version, and then the file changes on disk.
  restore.undo();
  expect(restored.isDirty).toBe(false);
  files.set(path.toString(), saveDocument(changed("from Git"), {}));
  await restored.reload();
  expect(restored.data.deck.slides[0]!.notes).toBe("from Git");
  // The restored version was made from the content before the change. Redo returns to it, and a save reports the change.
  restore.redo();
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  await expect(restored.save()).rejects.toThrow("changed externally");
  await restored.revert();
  // A version list with holes would hand over missing versions to the next rename.
  expect([...restored.captureHistory().states]).toEqual([restored.data]);
  expect(restored.isDirty).toBe(false);
});

it("reports a change on disk of a renamed document whose file changed before the rename", async () => {
  const { doc, changed, files, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  const history = doc.captureHistory();
  const changedFile = saveDocument(changed("from Git"), {});
  const renamed = await SlideDocument.open(uri("/renamed.ptica"), changedFile, storage, archiveFormat(), { history });
  files.set("/renamed.ptica", changedFile);
  await expect(renamed.save()).rejects.toThrow("changed externally");
  // Undo back to the saved version reads the file.
  const reload = vi.fn();
  renamed.onChangedOnDisk = reload;
  renamed.historyEdit(history, 1)!.undo();
  expect(reload).toHaveBeenCalled();
});

it("reports no edit that undo reverses for a backup whose file could not be read, so that it stays unsaved", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  const restored = await SlideDocument.open(path, new Uint8Array([0]), storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  const history = restored.captureHistory();
  expect(restored.historyEdit(history, 0)).toBeUndefined();
  const edits: SlideEdit[] = [];
  restored.onEdit = (edit) => edits.push(edit);
  restored.edit(changed("later"), {});
  edits[0]!.undo();
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
});

it("opens the file when its backup cannot be read, and reports it", async () => {
  const { path, storage, bytes } = await setup();
  const report = vi.fn();
  const restored = await SlideDocument.open(path, bytes, storage, archiveFormat(), { backup: new Uint8Array([0]), report });
  expect(restored.isDirty).toBe(false);
  expect(String(report.mock.calls[0]![0])).toContain("The unsaved edits in the backup could not be restored");
});

it("opens a backup as one edit after the saved version, so that undo returns to the file", async () => {
  const { doc, changed, files, path, storage } = await setup();
  doc.edit(changed("unsaved"), {});
  await doc.backup(uri("/backup"));
  const restored = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat(), {
    backup: files.get("/backup")!,
  });
  const history = restored.captureHistory();
  expect(history.states).toHaveLength(1);
  // The extension reports this edit to VS Code.
  const edit = restored.historyEdit(history, 0)!;
  edit.undo();
  expect(restored.isDirty).toBe(false);
  expect(restored.data.deck.slides[0]!.notes).not.toBe("unsaved");
  edit.redo();
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.slides[0]!.notes).toBe("unsaved");
  // Revert returns to the save point before the restored version.
  await restored.revert();
  expect(restored.isDirty).toBe(false);
  edit.redo();
  expect(restored.isDirty).toBe(false);
});

it("encodes an archive for an export or an import only up to the size the extension opens", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  const data = { deck, images: { photo: new Uint8Array(randomBytes(4000)) } };
  expect(loadDocument(encodeArchive(data)).deck).toEqual(data.deck);
  expect(() => encodeArchive(data, 2000)).toThrow("Document files must be at most 2000 bytes.");
});
