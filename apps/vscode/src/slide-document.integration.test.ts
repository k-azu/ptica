import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createImage, createSlide } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import type { CancellationToken, Uri } from "vscode";
import { archiveFormat, SlideDocument, type SlideEdit } from "./slide-document.ts";

const uri = (path: string) => ({ path, toString: () => path }) as Uri;
async function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const path = uri("/document.ptica");
  const bytes = saveDocument(deck, {});
  const files = new Map([[path.toString(), bytes]]);
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.toString())!),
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

it("編集時にはZIPや画像ファイルを書き込まず、ネイティブ履歴の復元と保存に対応する", async () => {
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

it("画像の追加・Undo・Redoを保持し、保存した単一ファイルから復元できる", async () => {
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

it("バックアップから未保存文書を復旧でき、元ファイルは上書きしない", async () => {
  const { doc, changed, files, storage, path, bytes } = await setup();
  doc.edit(changed("未保存"), {});
  const destination = uri("/backup");
  const backup = await doc.backup(destination);
  expect(files.get(path.toString())).toBe(bytes);
  const restored = await SlideDocument.open(path, bytes, storage, archiveFormat(), files.get(backup.id)!);
  expect(restored.isDirty).toBe(true);
  expect(restored.data.deck.slides[0]!.notes).toBe("未保存");
  await restored.save();
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("未保存");
  backup.delete();
  expect(storage.remove).toHaveBeenCalledWith(destination);
});

it("保存失敗・キャンセルは未保存状態を維持し、壊れたファイルの再読込で現状態を失わない", async () => {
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

it("外部の変更を黙って上書きせず、別名保存と変更の破棄ができる", async () => {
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

it("保存中の追加入力を保存済み扱いにせず、次回保存に含める", async () => {
  const { doc, changed, storage, files, path } = await setup();
  doc.edit(changed("先の変更"), {});
  let finish!: () => void;
  storage.write.mockImplementationOnce(async (key, value) => {
    await new Promise<void>((resolve) => {
      finish = resolve;
    });
    files.set(key.toString(), value);
  });
  const saving = doc.save();
  await vi.waitFor(() => expect(finish).toBeDefined());
  doc.edit(changed("保存中の変更"), {});
  finish();
  await saving;
  expect(doc.isDirty).toBe(true);
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("先の変更");
  await doc.save();
  expect(doc.isDirty).toBe(false);
  expect(loadDocument(files.get(path.toString())!).deck.slides[0]!.notes).toBe("保存中の変更");
});

const withImage = (size: number) => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "big", kind: "image", uri: "asset:big", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", [createImage("i", "big", createFrame(0, 0, 100, 100))]));
  return { deck, images: { big: new Uint8Array(size).fill(7) } };
};

// 100MiBの画像のCRCを計算する試験。タイムアウトは停止の検出だけに使う。
const LARGE_TEST_TIMEOUT = 60_000;
it(
  "100MiBを超える文書を開き、バックアップからも復元できる",
  async () => {
    const { deck, images } = withImage(101 * 1024 * 1024);
    const bytes = saveDocument(deck, images);
    const storage = { read: vi.fn(), write: vi.fn(), remove: vi.fn() };
    const doc = await SlideDocument.open(uri("/large.ptica"), bytes, storage, archiveFormat(), bytes);
    expect(doc.data.images.big!.length).toBe(images.big.length);
  },
  LARGE_TEST_TIMEOUT,
);

it("上限を超える文書は保存を失敗させ、ディスクの文書を書き換えない", async () => {
  const small = withImage(100);
  const path = uri("/document.ptica");
  const bytes = saveDocument(small.deck, small.images);
  const files = new Map([[path.toString(), bytes]]);
  const storage = {
    read: vi.fn(async (key: Uri) => files.get(key.toString())!),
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

it("改名先へ未保存の内容・保存位置・Undo履歴を渡し、ディスクを書き換えない", async () => {
  const { doc, storage, files, path, changed } = await setup();
  doc.edit(changed("保存した編集"), {});
  await doc.save();
  doc.edit(changed("未保存の編集"), {});
  const history = doc.captureHistory();
  const target = uri("/renamed.ptica");
  const disk = files.get(path.toString())!;
  files.set(target.toString(), disk);
  const renamed = await SlideDocument.open(target, disk, storage, archiveFormat());
  renamed.restoreHistory(history);
  expect(renamed.data.deck.slides[0]!.notes).toBe("未保存の編集");
  expect(renamed.isDirty).toBe(true);
  const last = renamed.historyEdit(2);
  last.undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("保存した編集");
  expect(renamed.isDirty).toBe(false);
  renamed.historyEdit(1).undo();
  expect(renamed.data.deck.slides[0]!.notes).toBe("");
  expect(renamed.isDirty).toBe(true);
  renamed.historyEdit(1).redo();
  last.redo();
  expect(renamed.data.deck).toEqual(doc.data.deck);
  expect(files.get(target.toString())).toBe(disk);
  expect(renamed.captureHistory().states).toEqual(history.states);
  files.set(target.toString(), new Uint8Array([1]));
  await expect(renamed.save()).rejects.toThrow("changed externally");
});

it("改名は現在までの履歴を引き継ぎ、取り消し済みの分岐や保存内容を混同しない", async () => {
  const { doc, edits, changed, storage, files, path } = await setup();
  doc.edit(changed("保存する編集"), {});
  await doc.save();
  edits[0]!.undo();
  const history = doc.captureHistory();
  expect(history.states).toHaveLength(1);
  expect(history.saved.deck.slides[0]!.notes).toBe("保存する編集");
  const next = await SlideDocument.open(path, files.get(path.toString())!, storage, archiveFormat());
  next.restoreHistory(history);
  expect(next.data.deck.slides[0]!.notes).toBe("");
  expect(next.isDirty).toBe(true);
  next.historyEdit(0).undo();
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
