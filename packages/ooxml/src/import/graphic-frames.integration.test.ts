import { chartExtension, chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, type Deck, Editor } from "@ptica/extension-office/model";
import type { PptxGraphicFrameReader, PptxGraphicFrameWriter } from "@ptica/ooxml";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { tableDeck } from "../../examples/table-deck.ts";
import { writePptx } from "../export.ts";
import { type ImportOptions, readPptx } from "./convert.ts";

/** Import with the chart extension's readers and, after them, readers that take precedence over them. */
const importWith = (data: Uint8Array, readers: readonly PptxGraphicFrameReader[], options: ImportOptions = {}) =>
  readPptx(data, options, { ...chartExtension.import, readerGroups: [readers] });
const exportWith = (deck: Deck, writers: readonly PptxGraphicFrameWriter[]) => writePptx(deck, {}, { writers });

const chartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const chartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const bookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const rid = `{${relationships}}id`;
// この合成資料のグラフは付属パーツに編集用ブックだけを持つ。データの格納形式は試験用。
const reader: PptxGraphicFrameReader = {
  uri: chartUri,
  extension: "example:bars",
  dataVersion: 1,
  read(data, context) {
    const ref = data.children.find((n) => typeof n !== "string" && n.namespace === chartUri && n.name === "chart");
    if (!ref || typeof ref === "string") return undefined;
    const chart = context.related(ref.attributes[rid]!, `${relationships}/chart`, chartType);
    if (!chart) return undefined;
    const external = chart.xml().children.find((n) => typeof n !== "string" && n.name === "externalData");
    if (!external || typeof external === "string" || external.attributes[rid] !== "rId1") return undefined;
    const book = chart.related("rId1", `${relationships}/package`, bookType);
    if (!book) return undefined;
    return { xml: strFromU8(chart.bytes()), workbook: Array.from(book.bytes()) };
  },
};
const writer: PptxGraphicFrameWriter = {
  extension: reader.extension,
  dataVersion: reader.dataVersion,
  write(element, context) {
    const data = element.data as { xml: string; workbook: number[] };
    const id = context.relate(`${relationships}/chart`, {
      directory: "charts",
      extension: "xml",
      contentType: chartType,
      data(part) {
        const book = part.relate(`${relationships}/package`, {
          directory: "embeddings",
          extension: "xlsx",
          contentType: bookType,
          data: Uint8Array.from(data.workbook),
        });
        if (book !== "rId1") throw Error("元のグラフからブックを参照できません");
        return data.xml;
      },
    });
    return { uri: chartUri, xml: `<c:chart xmlns:c="${chartUri}" r:id="${id}"/>` };
  },
};
const deck = createEmptyDeck();
const sourceFrame = createFrame(450000, 700000, 2500000, 1700000);
deck.slides.push(createSlide("s", [createChart("sales", sourceFrame, chartFromTsv("項目\t件数\nA\t2\nB\t5", "bar", "件数"))]));
const bytes = (await exportPptx(deck)).data;
it("棒グラフを登録拡張として読み、Editorで移動して元の系列・編集用ブックを書き戻す", () => {
  const input = importWith(bytes, [reader]);
  const element = input.deck.slides[0]!.elements[0]!;
  expect(element).toMatchObject({ type: "custom", extension: reader.extension, dataVersion: 1, frame: sourceFrame });
  const editor = new Editor(input.deck);
  const frame = { ...sourceFrame, x: sourceFrame.x + 127000 };
  expect(editor.transact({ operations: [{ type: "setElementProps", elementId: element.id, props: { frame } }] }).ok).toBe(true);
  const out = exportWith(editor.deck, [writer]);
  expect(out.data).toEqual(exportWith(editor.deck, [writer]).data);
  expect(importPptx(out.data).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    frame,
    data: { categories: ["A", "B"], series: [{ values: [2, 5] }] },
  });
  const book = (data: Uint8Array) => Object.entries(unzipSync(data)).find(([name]) => name.endsWith(".xlsx"))![1];
  expect(book(out.data)).toEqual(book(bytes));
  expect(importWith(out.data, [reader]).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    data: element.type === "custom" && element.data,
  });
});
it("未登録と辞退は標準の読み取りを使い、同じURIの登録を拒否する", () => {
  for (const readers of [[], [{ ...reader, read: () => undefined }]])
    expect(importWith(bytes, readers).deck.slides[0]!.elements[0]).toMatchObject({
      type: "custom",
      extension: "ptica.chart",
    });
  expect(() => importWith(bytes, [reader, reader])).toThrow(/Duplicate/);
});
it("独自のURIを登録して本文と診断を読み、未登録なら代替枠を返す", () => {
  const uri = "urn:example:caption";
  const { deck } = importWith(bytes, [reader]);
  const custom = exportWith(deck, [
    { ...writer, write: () => ({ uri, xml: '<s:caption xmlns:s="urn:example:caption">集計</s:caption>' }) },
  ]).data;
  const fallback = importPptx(custom);
  expect(fallback.deck.slides[0]!.elements[0]).toMatchObject({ type: "shape", frame: sourceFrame });
  expect(fallback.diagnostics).toContainEqual(expect.objectContaining({ code: "unsupported-element" }));
  const payload = { items: [""] };
  const customReader: PptxGraphicFrameReader = {
    ...reader,
    uri,
    extension: "example:caption",
    read(data, ctx) {
      expect(ctx.frame).toEqual(sourceFrame);
      const node = data.children.find((n) => typeof n !== "string" && n.namespace === uri && n.name === "caption");
      if (!node || typeof node === "string" || typeof node.children[0] !== "string") return undefined;
      payload.items[0] = node.children[0];
      ctx.warn("unsupported-caption-style", "Omitted the caption formatting.", "omitted");
      return payload;
    },
  };
  const result = importWith(custom, [customReader]);
  payload.items[0] = "変更";
  expect(result.deck.slides[0]!.elements[0]).toMatchObject({ type: "custom", extension: "example:caption", data: { items: ["集計"] } });
  expect(result.diagnostics).toContainEqual(expect.objectContaining({ code: "unsupported-caption-style", action: "omitted" }));
});
it("表もURIから選択し、辞退時は標準の結合範囲・行高とセル数上限を保つ", async () => {
  const input = (await exportPptx(tableDeck())).data;
  const uri = "http://schemas.openxmlformats.org/drawingml/2006/table";
  const tableReader: PptxGraphicFrameReader = {
    ...reader,
    uri,
    extension: "example:table",
    read(data) {
      expect(data.attributes.uri).toBe(uri);
      data.children.length = 0;
      return undefined;
    },
  };
  const standard = importPptx(input);
  const fallback = importWith(input, [tableReader]);
  expect(fallback.deck).toEqual(standard.deck);
  expect(fallback.diagnostics).toEqual(standard.diagnostics);
  const table = fallback.deck.slides[0]!.elements[0]!;
  expect(table).toMatchObject({ type: "table", cells: expect.arrayContaining([expect.objectContaining({ columnSpan: 3 })]) });
  expect(() => importWith(input, [tableReader], { limits: { elements: 4 } })).toThrow(/output elements/);
  const claimed = importWith(input, [{ ...tableReader, read: () => null }]);
  expect(claimed.deck.slides[0]!.elements[0]).toMatchObject({ type: "custom", extension: "example:table", data: null, frame: table.frame });
});
it("関係とcontent typeを検査し、拡張の文字列にも取り込み上限を適用する", () => {
  const probe: PptxGraphicFrameReader = {
    ...reader,
    read(data, ctx) {
      const ref = data.children.find((n) => typeof n !== "string" && n.name === "chart");
      if (!ref || typeof ref === "string") throw Error("グラフがありません");
      const id = ref.attributes[rid]!;
      expect(ctx.related(id, `${relationships}/image`, chartType)).toBeUndefined();
      expect(ctx.related(id, `${relationships}/chart`, bookType)).toBeUndefined();
      expect(ctx.related("missing", `${relationships}/chart`, chartType)).toBeUndefined();
      return "あ".repeat(40);
    },
  };
  expect(() => importWith(bytes, [probe], { limits: { textCharacters: 20 } })).toThrow(/output characters/);
});
