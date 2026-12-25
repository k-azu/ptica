import { createHash, randomBytes } from "node:crypto";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import type { CancellationToken, Uri } from "vscode";
import { loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import {
  checkFileSize,
  encodeArchive,
  MAX_DOCUMENT_FILE_BYTES,
  parseBackupId,
  SlideDocument,
  type SlideEdit,
  type Unsaved,
} from "./slide-document.ts";

const uri = (path: string) => ({ path, toString: () => path }) as Uri;
async function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const path = uri("/document.ptica");
  const bytes = officeSdk.saveDocument(deck, {});
  const files = new Map([[path.toString(), bytes]]);
  const storage = {
    read: vi.fn(async (key: Uri) => {
      const found = files.get(key.toString());
      if (!found) throw new Error(`File not found: ${key.toString()}`);
      return found;
    }),
    exists: vi.fn(async (key: Uri) => files.has(key.toString())),
    write: vi.fn(async (key: Uri, value: Uint8Array) => {
      files.set(key.toString(), value);
    }),
    remove: vi.fn(async (key: Uri) => {
      files.delete(key.toString());
    }),
  };
  const doc = await SlideDocument.open(path, storage);
  const edits: SlideEdit[] = [];
  /** The edits that joined the last one in `edits`, which VS Code is not told of again. */
  const merged: SlideEdit[] = [];
  doc.onEdit = (edit, joined) => (joined ? merged : edits).push(edit);
  const changed = (notes: string) => ({ ...doc.data.deck, slides: doc.data.deck.slides.map((s) => ({ ...s, notes })) });
  /** The file as another program writes it. */
  const writeOutside = (notes: string) => files.set(path.toString(), officeSdk.saveDocument(changed(notes), {}));
  const onDisk = (file = path) => loadDocument(files.get(file.toString())!).deck.slides[0]!.notes;
  /** The unsaved edits of a backup, as the editor reads them from the ID that VS Code passes back. */
  const fromBackup = (id: string): Unsaved => {
    const { file, ...kept } = parseBackupId(id);
    return { ...kept, data: async () => loadDocument(files.get(file)!) };
  };
  return { doc, files, storage, edits, merged, changed, writeOutside, onDisk, fromBackup, bytes, path };
}
const notes = (doc: SlideDocument) => doc.data.deck.slides[0]!.notes;

it("writes no file while editing, and supports VS Code's undo, redo and save", async () => {
  const { doc, storage, edits, changed, onDisk } = await setup();
  doc.edit(changed("edited"), {});
  expect(storage.write).not.toHaveBeenCalled();
  expect(doc.isDirty).toBe(true);
  edits[0]!.undo();
  expect(doc.isDirty).toBe(false);
  expect(notes(doc)).toBe("");
  edits[0]!.redo();
  await doc.save();
  expect(doc.isDirty).toBe(false);
  expect(onDisk()).toBe("edited");
  edits[0]!.undo();
  expect(doc.isDirty).toBe(true);
  edits[0]!.redo();
  expect(doc.isDirty).toBe(false);
});

it("returns to the version of each edit whatever the order VS Code calls the edits in", async () => {
  // VS Code keeps the undo stack. An edit made after an undo drops the edits after it there, and the document follows
  // without a position of its own.
  const { doc, edits, changed, onDisk } = await setup();
  doc.edit(changed("first"), {});
  doc.edit(changed("second"), {});
  await doc.save();
  edits[1]!.undo();
  edits[0]!.undo();
  doc.edit(changed("third"), {});
  doc.edit(changed("fourth"), {});
  // VS Code keeps its save point at two edits, where it now shows the fourth version as saved.
  expect(doc.isDirty).toBe(true);
  edits[3]!.undo();
  expect(notes(doc)).toBe("third");
  edits[2]!.undo();
  expect(notes(doc)).toBe("");
  expect(doc.isDirty).toBe(true);
  edits[2]!.redo();
  edits[3]!.redo();
  await doc.save();
  expect(onDisk()).toBe("fourth");
  expect(doc.isDirty).toBe(false);
});

it("makes one step of consecutive edits with the same merge key, until anything else happens", async () => {
  // The view sends typing in as many calls as its timing gives, and one undo removes all of it.
  const { doc, edits, merged, changed } = await setup();
  doc.edit(changed("a"), {}, "typing:t");
  doc.edit(changed("ab"), {}, "typing:t");
  doc.edit(changed("abc"), {}, "typing:t");
  expect(edits).toHaveLength(1);
  expect(merged).toEqual([edits[0], edits[0]]);
  edits[0]!.undo();
  expect(notes(doc)).toBe("");
  expect(doc.isDirty).toBe(false);
  edits[0]!.redo();
  expect(notes(doc)).toBe("abc");
  // Undo and redo, another key, an edit without a key such as from a tool, and a read of the file each end the run.
  doc.edit(changed("abcd"), {}, "typing:t");
  doc.edit(changed("abc"), {}, "delete:t");
  doc.edit(changed("tool"), {});
  doc.edit(changed("toolx"), {}, "typing:t");
  expect(edits).toHaveLength(5);
  await doc.revert();
  expect(notes(doc)).toBe("");
  doc.edit(changed("y"), {}, "typing:t");
  expect(edits).toHaveLength(6);
  expect(merged).toHaveLength(2);
  edits[4]!.undo();
  expect(notes(doc)).toBe("tool");
  edits[4]!.redo();
  expect(notes(doc)).toBe("toolx");
});

it("ends a run of merged edits at a save, where VS Code moves its save point", async () => {
  // An edit that joined one from before the save would count as saved in VS Code.
  const { doc, edits, changed, storage, files, onDisk } = await setup();
  doc.edit(changed("a"), {}, "typing:t");
  doc.edit(changed("ab"), {}, "typing:t");
  await doc.save();
  doc.edit(changed("abc"), {}, "typing:t");
  doc.edit(changed("abcd"), {}, "typing:t");
  expect(edits).toHaveLength(2);
  edits[1]!.undo();
  expect(notes(doc)).toBe("ab");
  expect(doc.isDirty).toBe(false);
  edits[1]!.redo();
  // Edits during a save, and those after it, make steps of their own too.
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(storage.write).toHaveBeenCalledTimes(2));
  doc.edit(changed("abcde"), {}, "typing:t");
  finish();
  await saving;
  doc.edit(changed("abcdef"), {}, "typing:t");
  expect(edits).toHaveLength(4);
  expect(onDisk()).toBe("abcd");
  edits[3]!.undo();
  expect(notes(doc)).toBe("abcde");
  edits[2]!.undo();
  expect(notes(doc)).toBe("abcd");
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

it("rejects an edit without the data of its images, and keeps an image whose ID names a member of objects", async () => {
  const { doc, files, path } = await setup();
  const deck = structuredClone(doc.data.deck);
  deck.assets.push({ id: "constructor", kind: "image", uri: "asset:constructor", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides[0]!.elements.push(createImage("img", "constructor", createFrame(0, 0, 100, 100)));
  expect(() => doc.edit(deck, {})).toThrow("Image data not found: constructor");
  expect(doc.isDirty).toBe(false);
  const image = new Uint8Array([1, 2, 3]);
  doc.edit(deck, { constructor: image, unused: new Uint8Array([9]) });
  expect(Object.keys(doc.data.images)).toEqual(["constructor"]);
  await doc.save();
  expect(loadDocument(files.get(path.toString())!).images.constructor).toEqual(image);
});

it("stays unsaved when a save fails or is canceled, and keeps the open version when the file cannot be read", async () => {
  const { doc, changed, storage, files, path } = await setup();
  doc.edit(changed("kept"), {});
  storage.write.mockRejectedValueOnce(new Error("write failed"));
  await expect(doc.save()).rejects.toThrow("write failed");
  expect(doc.isDirty).toBe(true);
  await expect(doc.save({ isCancellationRequested: true } as CancellationToken)).rejects.toThrow("canceled");
  const before = doc.data;
  files.set(path.toString(), new Uint8Array([0]));
  await expect(doc.revert()).rejects.toThrow(expect.objectContaining({ code: "invalid-archive" }));
  expect(doc.data).toBe(before);
  expect(doc.isDirty).toBe(true);
});

it("counts an edit made during a save as unsaved", async () => {
  // VS Code moves its save point to the edits made while a save runs.
  const { doc, changed, storage, files, onDisk } = await setup();
  doc.edit(changed("saved"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(storage.write).toHaveBeenCalled());
  doc.edit(changed("during the save"), {});
  finish();
  await saving;
  expect(onDisk()).toBe("saved");
  expect(doc.isDirty).toBe(true);
  await doc.save();
  expect(onDisk()).toBe("during the save");
});

it("does not silently overwrite a change made elsewhere, and can save as another file or revert", async () => {
  const { doc, changed, writeOutside, storage, files, path, onDisk } = await setup();
  doc.edit(changed("in the editor"), {});
  writeOutside("elsewhere");
  const external = files.get(path.toString());
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(storage.write).not.toHaveBeenCalled();
  const target = uri("/Copy.PTICA");
  await doc.saveAs(target);
  expect(onDisk(target)).toBe("in the editor");
  expect(files.get(path.toString())).toBe(external);
  // The document stays at its own file with its unsaved edits.
  expect(doc.isDirty).toBe(true);
  await expect(doc.saveAs(uri("/wrong.json"))).rejects.toThrow(".ptica file");
  const restore = vi.fn();
  doc.onRestore = restore;
  await doc.revert();
  expect(restore).toHaveBeenCalledWith(doc.data);
  expect(notes(doc)).toBe("elsewhere");
  expect(doc.isDirty).toBe(false);
  doc.edit(changed("after the revert"), {});
  await doc.saveAs(path);
  expect(onDisk()).toBe("after the revert");
  expect(doc.isDirty).toBe(false);
});

it("tells what the file holds that a save of the unsaved edits would lose, until that ends", async () => {
  const { doc, changed, files, writeOutside, path, bytes, edits } = await setup();
  writeOutside("not edited here");
  await doc.reload();
  // Without unsaved edits the document reads the file, and nothing is at stake.
  expect(doc.conflict).toBeUndefined();
  doc.edit(changed("mine"), {});
  expect(doc.conflict).toBeUndefined();
  writeOutside("theirs");
  await doc.reload();
  const first = doc.conflict!;
  expect(first.file!.deck.slides[0]!.notes).toBe("theirs");
  expect(first.changes).toEqual({ slides: [1], removed: 0, rest: false });
  // Further edits leave the same content at stake, and so does a watcher that reports the file again.
  doc.edit(changed("mine too"), {});
  await doc.reload();
  expect(doc.conflict).toBe(first);

  const two = { ...changed("theirs"), slides: [createSlide("t"), ...changed("theirs").slides] };
  files.set(path.toString(), officeSdk.saveDocument(two, {}));
  await doc.reload();
  expect(doc.conflict!.id).not.toBe(first.id);
  expect(doc.conflict!.changes).toEqual({ slides: [1, 2], removed: 0, rest: false });
  files.set(path.toString(), officeSdk.saveDocument({ ...two, slides: [two.slides[0]!] }, {}));
  await doc.reload();
  expect(doc.conflict!.changes).toEqual({ slides: [1], removed: 1, rest: false });
  files.set(path.toString(), new Uint8Array([0]));
  await doc.reload();
  expect(doc.conflict).toMatchObject({ file: undefined, changes: undefined });

  // A deleted file has nothing to lose, and one with the old content again has nothing new.
  files.delete(path.toString());
  await doc.reload();
  expect(doc.conflict).toBeUndefined();
  writeOutside("theirs");
  await doc.reload();
  expect(doc.conflict!.changes).toEqual({ slides: [1], removed: 0, rest: false });
  files.set(path.toString(), officeSdk.saveDocument(changed("not edited here"), {}));
  await doc.reload();
  expect(doc.conflict).toBeUndefined();
  await doc.save();
  expect(doc.isDirty).toBe(false);

  // The end of the unsaved edits ends the conflict too, and their return brings it back.
  doc.edit(changed("again"), {});
  files.set(path.toString(), bytes);
  await doc.reload();
  expect(doc.conflict).toBeDefined();
  edits.at(-1)!.undo();
  expect(doc.conflict).toBeUndefined();
  await doc.reload();
  expect(notes(doc)).toBe("");
  edits.at(-1)!.redo();
  expect(doc.conflict!.changes).toEqual({ slides: [1], removed: 0, rest: false });
});

it("writes over a change on disk only with the consent to lose that content", async () => {
  const { doc, changed, writeOutside, edits, onDisk } = await setup();
  doc.edit(changed("mine"), {});
  writeOutside("theirs");
  await expect(doc.save()).rejects.toThrow(expect.objectContaining({ code: "file-changed" }));
  // Content that came after the question is not what the person agreed to lose.
  doc.allowOverwrite(doc.conflict!.id);
  writeOutside("theirs, later");
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(onDisk()).toBe("theirs, later");
  doc.allowOverwrite(doc.conflict!.id);
  await doc.save();
  expect(onDisk()).toBe("mine");
  expect([doc.isDirty, doc.conflict]).toEqual([false, undefined]);
  // Undo and later edits belong to a file that the document knows.
  edits[0]!.undo();
  expect(doc.conflict).toBeUndefined();
  await doc.save();
  expect(onDisk()).toBe("");
});

it("asks nothing more of versions from either side of a change that the person wrote over", async () => {
  const { doc, changed, writeOutside, edits, onDisk } = await setup();
  doc.edit(changed("mine"), {});
  edits[0]!.undo();
  writeOutside("theirs");
  await doc.reload();
  edits[0]!.redo();
  expect(doc.conflict).toBeDefined();
  doc.allowOverwrite(doc.conflict!.id);
  await doc.save();
  expect(onDisk()).toBe("mine");
  // Undo brings back what the save wrote over.
  edits[0]!.undo();
  expect(notes(doc)).toBe("theirs");
  expect(doc.conflict).toBeUndefined();
  await doc.save();
  expect(onDisk()).toBe("theirs");
  writeOutside("a new change");
  doc.edit(changed("more"), {});
  await doc.reload();
  expect(doc.conflict!.changes).toEqual({ slides: [1], removed: 0, rest: false });
  await expect(doc.save()).rejects.toThrow("changed externally");
});

it("takes the content of the file as an edit whose undo brings the unsaved edits back", async () => {
  const { doc, changed, writeOutside, edits, storage, files, path, onDisk } = await setup();
  doc.edit(changed("mine"), {}, "typing:t");
  writeOutside("theirs");
  await doc.reload();
  const { id } = doc.conflict!;
  writeOutside("theirs, later");
  // The person chose the content that the bar told of, and the file has other content by now.
  expect(await doc.takeFile(id)).toBe(false);
  expect(notes(doc)).toBe("mine");
  const external = files.get(path.toString());
  expect(await doc.takeFile(doc.conflict!.id)).toBe(true);
  expect(notes(doc)).toBe("theirs, later");
  expect([doc.isDirty, doc.conflict]).toEqual([false, undefined]);
  // VS Code saves the edit to move its save point. The file has the content already.
  await doc.save();
  expect(storage.write).not.toHaveBeenCalled();
  expect(edits).toHaveLength(2);
  edits[1]!.undo();
  expect(notes(doc)).toBe("mine");
  expect(doc.isDirty).toBe(true);
  expect(doc.conflict!.changes).toEqual({ slides: [1], removed: 0, rest: false });
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(files.get(path.toString())).toBe(external);
  edits[1]!.redo();
  expect(notes(doc)).toBe("theirs, later");
  expect([doc.isDirty, doc.conflict]).toEqual([false, undefined]);
  // Again from the undone state, where the file is the one that the document read.
  edits[1]!.undo();
  expect(await doc.takeFile(doc.conflict!.id)).toBe(true);
  expect(notes(doc)).toBe("theirs, later");
  doc.edit(changed("on the new content"), {}, "typing:t");
  await doc.save();
  expect(onDisk()).toBe("on the new content");
});

it("keeps the edits when the content of the file cannot be taken", async () => {
  const { doc, changed, files, writeOutside, path } = await setup();
  doc.edit(changed("mine"), {});
  files.set(path.toString(), new Uint8Array([0]));
  await doc.reload();
  await expect(doc.takeFile(doc.conflict!.id)).rejects.toThrow(expect.objectContaining({ code: "invalid-archive" }));
  expect([notes(doc), doc.isDirty]).toEqual(["mine", true]);
  writeOutside("theirs");
  await doc.reload();
  doc.onRestore = () => {
    throw new Error("rejected");
  };
  await expect(doc.takeFile(doc.conflict!.id)).rejects.toThrow("rejected");
  expect([notes(doc), doc.isDirty]).toEqual(["mine", true]);
  expect(doc.conflict).toBeDefined();
});

it("leaves the file alone when it has the saved version, and writes that version again when the file is gone", async () => {
  const { doc, storage, files, path, bytes, writeOutside } = await setup();
  await doc.save();
  expect(storage.write).not.toHaveBeenCalled();
  const changedOnDisk = vi.fn();
  doc.onChangedOnDisk = changedOnDisk;
  writeOutside("theirs");
  await doc.save();
  // A document without unsaved edits reads the change instead of writing over it.
  expect(storage.write).not.toHaveBeenCalled();
  expect(changedOnDisk).toHaveBeenCalledTimes(1);
  files.delete(path.toString());
  await doc.save();
  expect(files.get(path.toString())).toEqual(bytes);
});

it("finds a change that arrives while the save prepares its bytes", async () => {
  const { doc, changed, storage, writeOutside, onDisk } = await setup();
  doc.edit(changed("mine"), {});
  storage.exists.mockImplementationOnce(async () => {
    writeOutside("theirs");
    return true;
  });
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(onDisk()).toBe("theirs");
  expect(doc.isDirty).toBe(true);
});

it("writes a file that was deleted again, and keeps the document when a revert finds no file", async () => {
  const { doc, changed, files, path, onDisk } = await setup();
  doc.edit(changed("kept"), {});
  files.delete(path.toString());
  await doc.revert();
  expect(notes(doc)).toBe("kept");
  expect(doc.isDirty).toBe(true);
  expect(await doc.reload()).toBe("kept");
  expect(notes(doc)).toBe("kept");
  await doc.save();
  expect(onDisk()).toBe("kept");
  expect(doc.isDirty).toBe(false);
});

it("reads a file that changed on disk while the document has no unsaved edits", async () => {
  const { doc, writeOutside, changed, onDisk } = await setup();
  const restore = vi.fn();
  doc.onRestore = restore;
  const settle = vi.fn(async () => true);
  // An unchanged file is not read into the document, and the view is not asked.
  expect(await doc.reload(settle)).toBe("kept");
  expect(settle).not.toHaveBeenCalled();
  expect(restore).not.toHaveBeenCalled();
  writeOutside("from Git");
  expect(await doc.reload(settle)).toBe("read");
  expect(settle).toHaveBeenCalledTimes(1);
  expect(restore).toHaveBeenCalledWith(doc.data);
  expect(notes(doc)).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  doc.edit(changed("next"), {});
  await doc.save();
  expect(onDisk()).toBe("next");
});

it("does not take the file that its own save wrote for a change on disk", async () => {
  const { doc, changed } = await setup();
  const restore = vi.fn();
  doc.onRestore = restore;
  doc.edit(changed("saved"), {});
  // The watcher reports the file while the save still runs.
  await Promise.all([doc.save(), doc.reload()]);
  await doc.reload();
  expect(restore).not.toHaveBeenCalled();
  expect(doc.isDirty).toBe(false);
});

it("puts off the read of a changed file until the view is ready, and counts the edits that arrive first as unsaved", async () => {
  const { doc, writeOutside, changed, onDisk } = await setup();
  writeOutside("from Git");
  // During IME composition the view is not ready, and the caller reads the file later.
  expect(await doc.reload(async () => false)).toBe("later");
  expect(notes(doc)).toBe("");
  expect(
    await doc.reload(async () => {
      doc.edit(changed("typed"), {});
      return true;
    }),
  ).toBe("kept");
  expect(notes(doc)).toBe("typed");
  expect(doc.isDirty).toBe(true);
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(onDisk()).toBe("from Git");
});

it("keeps unsaved edits when the file changes, and reads the file once undo returns to the saved version", async () => {
  const { doc, writeOutside, changed, edits, onDisk } = await setup();
  const changedOnDisk = vi.fn();
  doc.onChangedOnDisk = changedOnDisk;
  doc.edit(changed("first"), {});
  doc.edit(changed("second"), {});
  writeOutside("from Git");
  expect(await doc.reload()).toBe("kept");
  expect(notes(doc)).toBe("second");
  await expect(doc.save()).rejects.toThrow("changed externally");
  edits[1]!.undo();
  expect(changedOnDisk).not.toHaveBeenCalled();
  edits[0]!.undo();
  expect(changedOnDisk).toHaveBeenCalledTimes(1);
  expect(await doc.reload()).toBe("read");
  expect(notes(doc)).toBe("from Git");
  expect(doc.isDirty).toBe(false);

  // The edits were made on the earlier content of the file, so a save of them would undo the change on disk.
  edits[0]!.redo();
  expect(notes(doc)).toBe("first");
  expect(doc.isDirty).toBe(true);
  await expect(doc.save()).rejects.toThrow("after these edits began");
  expect(onDisk()).toBe("from Git");
  const copy = uri("/copy.ptica");
  await doc.saveAs(copy);
  expect(onDisk(copy)).toBe("first");
  // Undo returns to the content that was read from the file, where VS Code has its save point.
  edits[0]!.undo();
  expect(notes(doc)).toBe("from Git");
  expect(doc.isDirty).toBe(false);
  expect(changedOnDisk).toHaveBeenCalledTimes(1);
  doc.edit(changed("on the new content"), {});
  await doc.save();
  expect(onDisk()).toBe("on the new content");
});

it("keeps the open version when the session rejects the content of a changed file or of an undo", async () => {
  const { doc, writeOutside, changed, edits, onDisk } = await setup();
  doc.edit(changed("edited"), {});
  doc.onRestore = () => {
    throw new Error("rejected");
  };
  expect(() => edits[0]!.undo()).toThrow("rejected");
  expect(notes(doc)).toBe("edited");
  expect(doc.isDirty).toBe(true);
  await doc.save();
  writeOutside("from Git");
  await expect(doc.reload()).rejects.toThrow("rejected");
  expect(notes(doc)).toBe("edited");
  expect(doc.isDirty).toBe(false);
  // The file still holds other content, so a save reports it.
  doc.onRestore = () => {};
  doc.edit(changed("next"), {});
  await expect(doc.save()).rejects.toThrow("changed externally");
  expect(onDisk()).toBe("from Git");
});

it("restores an unsaved document from its backup without writing the file", async () => {
  const { doc, changed, files, storage, path, bytes, fromBackup, onDisk } = await setup();
  doc.edit(changed("unsaved"), {});
  const destination = uri("/backup");
  const backup = await doc.backup(destination);
  expect(files.get(path.toString())).toBe(bytes);
  const restored = await SlideDocument.open(path, storage, { unsaved: fromBackup(backup.id) });
  expect(restored.isDirty).toBe(true);
  expect(notes(restored)).toBe("unsaved");
  // VS Code shows a backup as saved after an edit and its undo, where the document still has the edits of the backup.
  const edits: SlideEdit[] = [];
  restored.onEdit = (edit) => edits.push(edit);
  restored.edit({ ...restored.data.deck, slides: restored.data.deck.slides.map((s) => ({ ...s, notes: "more" })) }, {});
  edits[0]!.undo();
  expect(notes(restored)).toBe("unsaved");
  expect(restored.isDirty).toBe(true);
  await restored.save();
  expect(onDisk()).toBe("unsaved");
  backup.delete();
  expect(storage.remove).toHaveBeenCalledWith(destination);
});

it("reports a change on disk when the file changed after the backup was written", async () => {
  const { doc, changed, writeOutside, storage, path, fromBackup, onDisk } = await setup();
  doc.edit(changed("unsaved"), {});
  const backup = await doc.backup(uri("/backup"));
  // Such as by a pull while VS Code was closed.
  writeOutside("from Git");
  const restored = await SlideDocument.open(path, storage, { unsaved: fromBackup(backup.id) });
  expect(notes(restored)).toBe("unsaved");
  await expect(restored.save()).rejects.toThrow("after these edits began");
  expect(onDisk()).toBe("from Git");
  // A backup of the restored document keeps that the edits were made on other content.
  const again = await restored.backup(uri("/backup-2"));
  expect(parseBackupId(again.id).outdated).toBe(true);
  await restored.revert();
  expect(notes(restored)).toBe("from Git");
  expect(restored.isDirty).toBe(false);
});

it("records in a backup taken during a save the file that the save writes", async () => {
  const { doc, changed, files, path } = await setup();
  doc.edit(changed("saved"), {});
  const [, backup] = await Promise.all([doc.save(), doc.backup(uri("/backup"))]);
  expect(parseBackupId(backup.id)).toEqual({
    file: "/backup",
    disk: createHash("sha256").update(files.get(path.toString())!).digest("hex"),
    outdated: false,
  });
});

it("opens a backup whose file is gone or does not open, and writes the file again on save", async () => {
  const { doc, changed, files, storage, path, fromBackup, onDisk } = await setup();
  doc.edit(changed("unsaved"), {});
  const backup = await doc.backup(uri("/backup"));
  files.delete(path.toString());
  const withoutFile = await SlideDocument.open(path, storage, { unsaved: fromBackup(backup.id) });
  expect(notes(withoutFile)).toBe("unsaved");
  expect(withoutFile.isDirty).toBe(true);
  await withoutFile.save();
  expect(onDisk()).toBe("unsaved");
  expect(withoutFile.isDirty).toBe(false);

  const broken = new Uint8Array([0]);
  files.set(path.toString(), broken);
  const overBroken = await SlideDocument.open(path, storage, { unsaved: fromBackup(backup.id) });
  expect(notes(overBroken)).toBe("unsaved");
  // The file is not the one that the edits were made on, so a save does not write over it.
  await expect(overBroken.save()).rejects.toThrow("after these edits began");
  await overBroken.saveAs(uri("/rescued.ptica"));
  expect(onDisk(uri("/rescued.ptica"))).toBe("unsaved");
  // Without unsaved edits, a file that does not open or is gone fails to open.
  await expect(SlideDocument.open(path, storage)).rejects.toThrow(expect.objectContaining({ code: "invalid-archive" }));
  files.delete(path.toString());
  await expect(SlideDocument.open(path, storage)).rejects.toThrow("File not found");
});

it("opens unsaved edits over a file that cannot be read, and reports the reason on a save", async () => {
  // Such as a file over the size limit or without permission, which once kept the edits of a backup out of reach.
  const { doc, changed, files, storage, path, bytes, fromBackup, onDisk } = await setup();
  doc.edit(changed("unsaved"), {});
  const backup = await doc.backup(uri("/backup"));
  const unreadable = async (key: Uri) => {
    if (key === path) throw new Error("Document files must be at most 100 MiB.");
    return files.get(key.toString())!;
  };
  storage.read.mockImplementation(unreadable);
  const restored = await SlideDocument.open(path, storage, { unsaved: fromBackup(backup.id) });
  expect(notes(restored)).toBe("unsaved");
  expect(restored.isDirty).toBe(true);
  await expect(restored.save()).rejects.toThrow("at most 100 MiB");
  expect(files.get(path.toString())).toBe(bytes);
  await restored.saveAs(uri("/rescued.ptica"));
  expect(onDisk(uri("/rescued.ptica"))).toBe("unsaved");
  await expect(SlideDocument.open(path, storage)).rejects.toThrow("at most 100 MiB");
});

it("opens the file and reports when the backup cannot be read", async () => {
  const { storage, path, files } = await setup();
  const report = vi.fn();
  const unsaved: Unsaved = {
    data: async () => {
      throw new Error("backup is gone");
    },
  };
  // VS Code passes the backup again at each open, so a failure to open would keep the document closed.
  const opened = await SlideDocument.open(path, storage, { unsaved, report });
  expect(opened.isDirty).toBe(false);
  expect(report).toHaveBeenCalledWith(new Error("backup is gone"));
  // Without the file either, the open fails with the reason of the file.
  files.delete(path.toString());
  await expect(SlideDocument.open(path, storage, { unsaved, report })).rejects.toThrow("File not found");
});

it("reads the ID of a backup, and takes the URI that earlier versions used as the ID", () => {
  expect(parseBackupId("file:///backups/1")).toEqual({ file: "file:///backups/1" });
  expect(parseBackupId('{"file":"file:///backups/1","disk":"abc","outdated":true}')).toEqual({
    file: "file:///backups/1",
    disk: "abc",
    outdated: true,
  });
  expect(() => parseBackupId('{"disk":"abc"}')).toThrow("Invalid backup ID");
});

it("carries the edits that could not be saved before a rename to the document that opens at the new path", async () => {
  const { doc, changed, writeOutside, files, storage, path, onDisk } = await setup();
  doc.edit(changed("unsaved"), {});
  const target = uri("/renamed.ptica");
  files.set(target.toString(), files.get(path.toString())!);
  const moved = await SlideDocument.open(target, storage, { unsaved: doc.unsaved() });
  expect(notes(moved)).toBe("unsaved");
  expect(moved.isDirty).toBe(true);
  await moved.save();
  expect(onDisk(target)).toBe("unsaved");

  // The save failed because the file changed on disk. The edits stay unsaved, and a save still reports the change.
  doc.edit(changed("conflicting"), {});
  writeOutside("from Git");
  await expect(doc.save()).rejects.toThrow("changed externally");
  const conflicting = await SlideDocument.open(path, storage, { unsaved: doc.unsaved() });
  expect(notes(conflicting)).toBe("conflicting");
  await expect(conflicting.save()).rejects.toThrow("after these edits began");
  expect(onDisk()).toBe("from Git");
});

it("limits the size of the files it reads and writes", async () => {
  expect(() => checkFileSize(MAX_DOCUMENT_FILE_BYTES)).not.toThrow();
  expect(() => checkFileSize(MAX_DOCUMENT_FILE_BYTES + 1)).toThrow("at most 100 MiB");
  expect(() => checkFileSize(11, 10)).toThrow("at most 10 bytes");
  const { storage, path, bytes, files } = await setup();
  const doc = await SlideDocument.open(path, storage, { maxBytes: bytes.length + 100 });
  // Random text does not compress.
  const deck = { ...doc.data.deck, slides: doc.data.deck.slides.map((s) => ({ ...s, notes: randomBytes(1000).toString("hex") })) };
  doc.edit(deck, {});
  expect(() => encodeArchive(doc.data, bytes.length + 100)).toThrow("at most");
  await expect(doc.save()).rejects.toThrow("at most");
  await expect(doc.saveAs(uri("/copy.ptica"))).rejects.toThrow("at most");
  expect(files.get(path.toString())).toBe(bytes);
  expect(files.has("/copy.ptica")).toBe(false);
  expect(doc.isDirty).toBe(true);
  // A backup keeps the edits of a document that is too large to save.
  const backup = await doc.backup(uri("/backup"));
  expect(loadDocument(files.get(parseBackupId(backup.id).file)!).deck).toEqual(deck);
});
