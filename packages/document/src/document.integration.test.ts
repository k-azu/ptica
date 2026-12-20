import {
  addSlide,
  addStandardMaster,
  createEmptyDeck,
  createFrame,
  createImage,
  createSlide,
  type Deck,
  Editor,
  setDefaultMasterLayout,
} from "@ptica/core";
import { importMasters } from "@ptica/core/engine";
import * as office from "@ptica/extension-office/model";
import { strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { DEFAULT_MAX_DOCUMENT_BYTES, loadDocument, saveDocument } from "./index.ts";

const deck = createEmptyDeck();
deck.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 2, pixelHeight: 1 });
deck.slides.push(createSlide("s", [createImage("picture", "image", createFrame(0, 0, 100, 50))]));
const images = { image: new Uint8Array([137, 80, 78, 71]) };

describe("文書ファイル", () => {
  it("取り込んだマスターの画像は元ファイルへの参照なしで保存・再読込できる", () => {
    const source = structuredClone(deck);
    source.masters = [{ id: "m", name: "画像原本", background: source.slides[0]!.background, elements: source.slides[0]!.elements }];
    source.slides = [];
    const editor = new Editor(createEmptyDeck());
    const imported = importMasters(editor.deck, source, ["m"]);
    expect(editor.transact({ operations: imported.operations }).ok).toBe(true);
    const copies = Object.fromEntries(Object.keys(imported.assetIds).map((id) => [id, images.image.slice()]));
    const restored = loadDocument(saveDocument(editor.deck, copies));
    expect(restored.deck).toEqual(editor.deck);
    expect(restored.images).toEqual(copies);
    expect(restored.deck.assets[0]!.uri).toBe(`asset:${Object.keys(copies)[0]}`);
  });
  it("既定レイアウトを保存・再読込した後も同じ原本から追加する", () => {
    const editor = new Editor(createEmptyDeck());
    editor.transact({ operations: addStandardMaster(editor.deck, "standard") });
    const id = editor.deck.masterLayouts![1]!.id;
    editor.transact({ operations: setDefaultMasterLayout(editor.deck, id) });
    const loaded = loadDocument(saveDocument(editor.deck, {}));
    expect(loaded.deck).toEqual(editor.deck);
    const restored = new Editor(loaded.deck);
    expect(restored.transact({ operations: addSlide(restored.deck, "new") }).ok).toBe(true);
    expect(restored.deck.slides[0]!.masterLayoutId).toBe(id);
    expect(restored.deck.slides[0]!.elements).toHaveLength(3);
  });
  it("saves and restores the structure, text and formatting of merged tables", () => {
    const source = office.createEmptyDeck();
    for (const id of ["merged", "split"])
      source.slides.push(office.createSlide(`slide-${id}`, [office.createTable(id, office.createFrame(0, 0, 4572000, 2286000), 4, 4)]));
    const editor = new office.Editor(source);
    const apply = (operations: office.Operation[]) => expect(editor.transact({ operations }).ok).toBe(true);
    const cells = (id: string) =>
      (editor.deck.slides.find((slide) => slide.id === `slide-${id}`)!.elements[0] as office.TableElement).cells;
    // One table keeps a merged cell. The other is merged, changed and split again, which leaves new rows and cells.
    for (const id of ["merged", "split"]) {
      apply(office.mergeTableCells(editor.deck, id, { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }));
      if (id === "split") {
        apply(office.changeTableAxis(editor.deck, id, "row", 1, "insert"));
        apply(office.changeTableAxis(editor.deck, id, "column", 0, "delete"));
        apply(office.splitTableCell(editor.deck, id, cells(id)[0]!.id));
      }
      for (const cell of cells(id))
        apply(office.setPlainText(editor.deck, { elementId: id, cellId: cell.id }, `Row ${cell.row + 1}, column ${cell.column + 1}`));
      const { id: cellId, text } = cells(id)[0]!;
      const paragraphs = text.paragraphs.map((paragraph) => ({
        ...paragraph,
        align: "center" as const,
        inlines: paragraph.inlines.map((inline) =>
          inline.type === "text" ? { ...inline, style: { ...inline.style, bold: true } } : inline,
        ),
      }));
      apply(
        office.setTableCellProps(editor.deck, id, cellId, {
          fill: { kind: "solid", color: { kind: "rgb", value: "D9EAF7" } },
          text: { ...text, anchor: "middle", paragraphs },
        }),
      );
    }
    expect(cells("merged")[0]).toMatchObject({ rowSpan: 2, columnSpan: 2 });
    const stored = officeSdk.storeDocument(editor.deck);
    expect(loadDocument(saveDocument(stored, {})).deck).toEqual(stored);
  });
  it("v1文書をv2へ変換して画像も復元する", () => {
    const parts = unzipSync(saveDocument(deck, images));
    parts["document.json"] = strToU8(JSON.stringify({ format: "ptica", version: 1, deck: { ...deck, schemaVersion: 1 } }));
    expect(loadDocument(zipSync(parts))).toEqual({ deck, images });
  });
  it("JSON・画像を損失なく復元し、同じ入力は同じバイト列になる", () => {
    const bytes = saveDocument(deck, images);
    const restored = loadDocument(bytes);
    expect(restored).toEqual({ deck, images });
    expect(saveDocument(restored.deck, restored.images)).toEqual(bytes);
    restored.deck.slides[0]!.notes = "変更";
    expect(deck.slides[0]!.notes).toBe("");
  });
  it("画像は再圧縮せずに格納し、文書JSONは圧縮する", () => {
    const methods: Record<string, number> = {};
    unzipSync(saveDocument(deck, images), {
      filter: (file) => {
        methods[file.name] = file.compression;
        return false;
      },
    });
    expect(methods).toEqual({ "document.json": 8, "assets/image": 0 });
  });
  it("画像の欠落を保存時と読み込み時に拒否する", () => {
    expect(() => saveDocument(deck, {})).toThrow("image data");
    const parts = unzipSync(saveDocument(deck, images));
    delete parts["assets/image"];
    expect(() => loadDocument(zipSync(parts))).toThrow("image data");
  });
  it("不正・未知のスキーマと展開サイズ超過を拒否する", () => {
    const parts = unzipSync(saveDocument(deck, images));
    parts["document.json"] = strToU8(JSON.stringify({ format: "ptica", version: 1, deck: { ...deck, schemaVersion: 999 } }));
    expect(() => loadDocument(zipSync(parts))).toThrow("Unsupported document schema version");
    expect(() => loadDocument(new Uint8Array([1, 2, 3]))).toThrow(expect.objectContaining({ code: "invalid-archive" }));
    const saved = saveDocument(deck, images);
    expect(() => loadDocument(saved, saved.length)).toThrow("limit");
  });
});

it("本文・画像のCRC不一致を読込時に拒否する", () => {
  const parts = unzipSync(saveDocument(deck, images));
  for (const name of ["document.json", "assets/image"]) {
    const bytes = zipSync(parts, { level: 0 });
    const pattern = parts[name]!;
    const start = bytes.findIndex((_, i) => pattern.every((b, j) => bytes[i + j] === b));
    expect(start).toBeGreaterThan(0);
    bytes[start + pattern.length - 1]! ^= 1;
    expect(() => loadDocument(bytes)).toThrow(/CRC/);
  }
});

it("圧縮データの実展開量と両ヘッダーの宣言サイズを照合する", () => {
  const bytes = zipSync({ "document.json": strToU8("a".repeat(100000)) });
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const central = view.getUint32(bytes.length - 6, true);
  view.setUint32(22, 10, true);
  view.setUint32(central + 24, 10, true);
  expect(() => loadDocument(bytes)).toThrow(/expanded size/);
});

it("各粒度のメタデータをJSONの予約語も解釈せず保存・再読込する", async () => {
  const { createTable, createTextBox, createTextBody, createGroup } = await import("@ptica/core");
  const metadata = { app: { type: "table", kind: "theme", value: "accent1", id: "external", nested: [null, true, 1, "文字"] } };
  const source = createEmptyDeck();
  const table = createTable("t", createFrame(0, 0, 2000000, 1000000), 2, 2);
  for (const owner of [source, table, ...table.rows, ...table.columns, ...table.cells]) owner.metadata = metadata;
  const text = createTextBox("text", createFrame(0, 0, 1000000, 1000000), createTextBody([]));
  text.metadata = JSON.parse('{"__proto__":{"safe":true},"app":{"type":"custom","fallback":true}}');
  const group = createGroup("g", [table, text]);
  group.metadata = metadata;
  const slide = createSlide("s", [group]);
  slide.metadata = metadata;
  source.slides.push(slide);
  source.sections = [{ id: "sec", name: "章", slideIds: ["s"], metadata }];
  const bytes = saveDocument(source, {});
  const restored = loadDocument(bytes);
  expect(restored.deck).toEqual(source);
  expect(saveDocument(restored.deck, restored.images)).toEqual(bytes);
  expect(new Editor(restored.deck).deck).toEqual(source);
});

const largeDocument = (size: number) => {
  const large = createEmptyDeck();
  large.assets.push({ id: "big", kind: "image", uri: "asset:big", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  large.slides.push(createSlide("s"));
  return { large, data: { big: new Uint8Array(size).fill(7) } };
};

// 100MiBの画像のCRCを計算する試験。タイムアウトは停止の検出だけに使う。
const LARGE_TEST_TIMEOUT = 60_000;
it(
  "100MiBを超える文書も既定の上限で保存して読み込める",
  () => {
    const { large, data } = largeDocument(101 * 1024 * 1024);
    const loaded = loadDocument(saveDocument(large, data));
    expect(loaded.images.big!.length).toBe(data.big.length);
  },
  LARGE_TEST_TIMEOUT,
);

const canSave = (deck: Deck, images: Record<string, Uint8Array>, maxBytes: number) => {
  try {
    saveDocument(deck, images, { maxBytes });
    return true;
  } catch {
    return false;
  }
};

it("読み込めない大きさの文書は保存の時点で失敗する", () => {
  const { large, data } = largeDocument(2000);
  expect(() => saveDocument(large, data, { maxBytes: 1000 })).toThrow("limit");
  // 保存を通る最小の上限でも読み込める。保存と読み込みの判定がずれると、保存した文書を開けなくなる。
  let limit = 2000;
  while (!canSave(large, data, limit)) limit++;
  const saved = saveDocument(large, data, { maxBytes: limit });
  expect(loadDocument(saved, limit).images.big!.length).toBe(2000);
  expect(() => loadDocument(saved, limit - 1)).toThrow("limit");
  expect(DEFAULT_MAX_DOCUMENT_BYTES).toBe(1024 * 1024 * 1024);
});

describe("a saved document reopens", () => {
  /** A deck with `count` images, the first with the given ID, and the image data for them. */
  function withImages(first: string, count: number) {
    const d = createEmptyDeck();
    d.slides.push(createSlide("s", [createImage("picture", first, createFrame(0, 0, 100, 50))]));
    const data: Record<string, Uint8Array> = Object.create(null);
    for (let i = 0; i < count; i++) {
      const id = i ? `${first}${i}` : first;
      d.assets.push({ id, kind: "image", uri: `asset:${id}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
      data[id] = images.image;
    }
    return { deck: d, images: data };
  }

  it.each([".", ".."])("rejects the image ID %j when saving, since reading rejects it as a file name", (id) => {
    const { deck: d, images: data } = withImages(id, 1);
    // Depending on the schema version, validation can reject such an ID before the archive check does.
    expect(() => saveDocument(d, data)).toThrow(
      new RegExp(`The image ID "${id.replaceAll(".", "\\.")}" cannot be used|must match pattern`),
    );
  });

  it("allows IDs with dots that are valid file names", () => {
    const { deck: d, images: data } = withImages(".hidden", 1);
    expect(loadDocument(saveDocument(d, data)).deck.assets.map((a) => a.id)).toEqual([".hidden"]);
  });

  it("saves and reopens the most files the archive can hold, and rejects one more when saving", () => {
    // document.json and 9,999 images make 10,000 entries.
    const most = withImages("img", 9999);
    expect(loadDocument(saveDocument(most.deck, most.images)).deck.assets).toHaveLength(9999);
    const tooMany = withImages("img", 10000);
    expect(() => saveDocument(tooMany.deck, tooMany.images)).toThrow("10001 files");
  });

  it.each(["hasOwnProperty", "toString", "constructor"])(
    "does not read Object.prototype for asset ID %j when given a plain images object",
    (id) => {
      const { deck: d, images: data } = withImages(id, 1);
      expect(() => saveDocument(d, {})).toThrow(`Missing image data: ${id}`);
      const reopened = loadDocument(saveDocument(d, { [id]: data[id]! }));
      expect(reopened.deck.assets.map((a) => a.id)).toEqual([id]);
      expect(reopened.images[id]).toEqual(data[id]);
    },
  );
});
