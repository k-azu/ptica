import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/extension-office/app-api";
import { DEFAULT_IMPORT_LIMITS, type ImportOptions, PptxImportError } from "@ptica/ooxml";
import { createSlideSdk } from "@ptica/sdk";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { BAR_CHART_ID, barChartExtension } from "./index.ts";

const extensions = barChartExtension.model;
const sdk = createSlideSdk(officeExtension, barChartExtension);
const read = (data: Uint8Array, options?: ImportOptions) => sdk.importPptx(data, options);
const write = async (deck: ReturnType<typeof createEmptyDeck>) => (await sdk.exportPptx(sdk.storeDocument(deck))).data;
async function chartPptx(kind: "bar" | "line" = "bar") {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("sales", createFrame(300000, 400000, 5000000, 3000000), chartFromTsv("項目\t計\nA\t2\nB\t5", kind, "集計")),
    ]),
  );
  return (await exportPptx(deck)).data;
}
function bookIn(data: Uint8Array) {
  return Object.entries(unzipSync(data)).find(([name]) => name.endsWith(".xlsx"))![1];
}
async function withWorkbook(formula = "<f>1+1</f>") {
  const parts = unzipSync(await chartPptx());
  const name = Object.keys(parts).find((key) => key.endsWith(".xlsx"))!;
  const book = unzipSync(parts[name]!);
  const replace = (file: string, before: string, after: string) => {
    const text = strFromU8(book[file]!);
    expect(text).toContain(before);
    book[file] = strToU8(text.replace(before, after));
  };
  replace("xl/workbook.xml", "</sheets>", '<sheet name="控え" sheetId="2" r:id="rId2"/></sheets>');
  replace(
    "xl/_rels/workbook.xml.rels",
    "</Relationships>",
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
  );
  replace(
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
  );
  replace("xl/worksheets/sheet1.xml", '<c r="B2"><v>2</v>', `<c r="B2">${formula}<v>2</v>`);
  book["xl/worksheets/sheet2.xml"] = strToU8(
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>1+2</f><v>3</v></c></row></sheetData></worksheet>',
  );
  parts[name] = zipSync(book);
  return zipSync(parts);
}
it("取り込んだExcelは移動でバイト一致し、値の編集は対象セルだけを変更する", async () => {
  const bytes = await withWorkbook(),
    book = bookIn(bytes);
  const result = read(bytes);
  const el = result.deck.slides[0]!.elements[0]!;
  expect(el).toMatchObject({
    type: "custom",
    extension: BAR_CHART_ID,
    data: {
      points: [
        { label: "A", value: 2 },
        { label: "B", value: 5 },
      ],
    },
  });
  const editor = new Editor(result.deck, { extensions });
  expect(
    editor.transact({
      operations: [{ type: "setElementProps", elementId: el.id, props: { frame: { ...el.frame, x: el.frame.x + 127000 } } }],
    }).ok,
  ).toBe(true);
  expect(bookIn(await write(editor.deck))).toEqual(book);
  const initial = editor.deck;
  // The workbook refuses to change a formula cell with a code of its own, which the registry passes on.
  expect(() => extensions.command("barChart.setValues", initial, { elementId: el.id, values: [7, 5] })).toThrow(
    expect.objectContaining({ code: "unsupported-workbook", message: "Cannot change a formula cell: B2" }),
  );
  const operations = extensions.command("barChart.setValues", initial, { elementId: el.id, values: [2, 8] });
  expect(editor.transact({ operations }).ok).toBe(true);
  const revised = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(initial);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(revised);
  const doc = loadDocument(officeSdk.saveDocument(editor.deck, {})).deck;
  const out = await write(doc);
  expect(await write(doc)).toEqual(out);
  const after = unzipSync(bookIn(out)),
    before = unzipSync(book);
  const sheet = "xl/worksheets/sheet1.xml";
  expect(strFromU8(after[sheet]!)).toBe(strFromU8(before[sheet]!).replace('<c r="B3"><v>5</v>', '<c r="B3"><v>8</v>'));
  expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
  for (const key of Object.keys(before).filter((k) => k !== sheet)) expect(after[key]).toEqual(before[key]);
  expect(read(out).deck.slides[0]!.elements[0]).toMatchObject({ type: "custom", data: { points: [{ value: 2 }, { value: 8 }] } });
  expect(importPptx(out).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    data: { series: [{ values: [2, 8] }] },
  });
});
it("配列数式の出力範囲のセルは変更しない", async () => {
  const { deck } = read(await withWorkbook('<f t="array" ref="B2:B3">ROW(B2:B3)</f>'));
  const el = deck.slides[0]!.elements[0]!;
  expect(() => extensions.command("barChart.setValues", deck, { elementId: el.id, values: [2, 7] })).toThrow(/formula/);
});
it("折れ線を標準処理に戻す際、確認したグラフXMLを二重に上限へ計上しない", async () => {
  const bytes = await chartPptx("line");
  // 標準経路がちょうど通る上限を求め、拡張を有効にしても同じ資料を開けることを照合する。
  let lo = 1,
    hi: number = DEFAULT_IMPORT_LIMITS.xmlNodes;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    try {
      importPptx(bytes, { limits: { xmlNodes: mid } });
      hi = mid;
    } catch (error) {
      if (!(error instanceof PptxImportError) || error.code !== "limit-exceeded") throw error;
      lo = mid + 1;
    }
  }
  expect(read(bytes, { limits: { xmlNodes: lo } }).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
  });
});
it("他のグラフは標準処理に渡し、拡張の出力からはブックを二重に保存しない", async () => {
  expect(read(await chartPptx("line")).deck.slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    data: { kind: "line" },
  });
  const el = read(await chartPptx()).deck.slides[0]!.elements[0]!;
  expect(el.type).toBe("custom");
  if (el.type === "custom") expect(el.data).not.toHaveProperty("source");
});

it("SDKの登録順にかかわらず専用の棒グラフを優先し、折れ線はOfficeの変換器へ渡す", async () => {
  for (const sdk of [
    createSlideSdk(barChartExtension),
    createSlideSdk(officeExtension, barChartExtension),
    createSlideSdk(barChartExtension, officeExtension),
  ]) {
    const bar = sdk.importPptx(await chartPptx()).deck;
    expect(bar.slides[0]!.elements[0]).toMatchObject({ type: "custom", extension: BAR_CHART_ID });
    const file = await sdk.exportPptx(bar);
    expect(bookIn(file.data)).toBeDefined();
    if (sdk.extensions.definition("ptica.chart"))
      expect(sdk.importPptx(await chartPptx("line")).deck.slides[0]!.elements[0]).toMatchObject({ extension: "ptica.chart" });
  }
});

it("rejects renaming a category of a chart with an original workbook, since export could not write it", async () => {
  const deck = read(await withWorkbook()).deck;
  const el = deck.slides[0]!.elements[0]!;
  if (el.type !== "custom") throw new Error("Expected a bar chart.");
  const editor = new Editor(deck, { extensions });
  const before = editor.deck;
  const data = structuredClone(el.data) as { points: { label: string }[] };
  data.points[0]!.label = "Renamed";
  expect(editor.transact({ operations: [{ type: "setCustomData", elementId: el.id, dataVersion: 1, data }] }).ok).toBe(false);
  expect(editor.deck).toBe(before);
  // Changing only the values still exports.
  const operations = extensions.command("barChart.setValues", deck, { elementId: el.id, values: [2, 8] });
  expect(editor.transact({ operations }).ok).toBe(true);
  await expect(write(editor.deck)).resolves.toBeInstanceOf(Uint8Array);
});
