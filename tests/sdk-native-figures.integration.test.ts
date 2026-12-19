// @vitest-environment happy-dom
import { createEmptyDeck, createFrame, createSlide } from "@ptica/core";
import { chartExtension, chartFromTsv, createChart } from "@ptica/extension-chart";
import { createChartRenderers } from "@ptica/extension-chart/renderer";
import { officeExtension } from "@ptica/extension-office";
import { createVennDiagram, insertSmartArtNode, readSmartArt, smartArtExtension } from "@ptica/extension-smartart";
import { createSlideSdk } from "@ptica/sdk";
import { createRenderSdk } from "@ptica/sdk/render";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";

it("SmartArtだけを登録したSDKでベン図を出力し、取り込み後に追加した項目を再保存できる", async () => {
  const sdk = createSlideSdk(smartArtExtension);
  const deck = createEmptyDeck();
  const venn = createVennDiagram("venn", createFrame(0, 0, 4000000, 4000000), ["甲", "乙"]);
  deck.slides.push(createSlide("s", [venn]));
  const result = await sdk.exportPptx(deck);
  expect(result.diagnostics).toEqual([]);
  expect(strFromU8(unzipSync(result.data)["ppt/slides/slide1.xml"]!)).toContain("<dgm:relIds");
  const imported = sdk.importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  const group = imported.deck.slides[0]!.elements[0]!;
  if (group.type !== "group") throw new Error("ベン図がありません");
  expect(readSmartArt(group)?.nodes).toHaveLength(2);
  const editor = sdk.createEditor(imported.deck);
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, group.id, "new", 1, "丙") }).ok).toBe(true);
  const saved = await sdk.exportPptx(editor.deck);
  expect(saved.diagnostics).toEqual([]);
  const again = sdk.importPptx(saved.data);
  expect(again.diagnostics).toEqual([]);
  const edited = again.deck.slides[0]!.elements[0]!;
  if (edited.type !== "group") throw new Error("編集後のベン図がありません");
  const nodes = readSmartArt(edited)!.nodes;
  expect(nodes).toHaveLength(3);
  expect(edited.children.find((child) => child.id === nodes[1]!.textId)).toMatchObject({
    text: { paragraphs: [{ inlines: [{ text: "丙" }] }] },
  });
});

it("グラフだけを登録したSDKで描画し、再取り込み後に編集した系列をネイティブグラフに保存できる", async () => {
  const sdk = createRenderSdk({ ...chartExtension, renderers: createChartRenderers() });
  const deck = createEmptyDeck();
  const chart = createChart("c", createFrame(0, 0, 4000000, 3000000), chartFromTsv("項目\t件数\n甲\t2", "bar", "集計"));
  deck.slides.push(createSlide("s", [chart]));
  expect(sdk.renderSlide(deck, "s", { document }).textContent).toContain("集計");
  const result = await sdk.exportPptx(deck);
  expect(result.diagnostics).toMatchObject([{ severity: "warning", code: "chart-layout-approximation" }]);
  const files = unzipSync(result.data);
  expect(strFromU8(files["ppt/charts/chart1.xml"]!)).toContain("<c:barChart>");
  expect(Object.keys(files).some((name) => name.startsWith("ppt/embeddings/") && name.endsWith(".xlsx"))).toBe(true);
  const imported = sdk.importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  const native = imported.deck.slides[0]!.elements[0]!;
  expect(native).toMatchObject({ type: "custom", data: { series: [{ name: "件数", values: [2] }] } });
  const editor = sdk.createEditor(imported.deck);
  const data = chartFromTsv("項目\t件数\n甲\t5", "bar", "集計");
  expect(editor.transact({ operations: [{ type: "setCustomData", elementId: native.id, dataVersion: 1, data }] }).ok).toBe(true);
  const saved = await sdk.exportPptx(editor.deck);
  expect(saved.diagnostics).toMatchObject([{ severity: "warning", code: "chart-layout-approximation" }]);
  const again = sdk.importPptx(saved.data);
  expect(again.diagnostics).toEqual([]);
  expect(again.deck.slides[0]!.elements[0]).toMatchObject({ data: { series: [{ name: "件数", values: [5] }] } });
});

it("グラフとSmartArtを併用したSDKはOffice構成と同じPPTXを出力し、双方の編集データを復元する", async () => {
  const figures = createSlideSdk(chartExtension, smartArtExtension);
  const office = createSlideSdk(officeExtension);
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 4000000, 3000000);
  deck.slides.push(
    createSlide("s", [createVennDiagram("venn", frame, ["甲", "乙"]), createChart("c", frame, chartFromTsv("項目\t件数\n甲\t2", "bar"))]),
  );
  const result = await figures.exportPptx(deck);
  expect(await office.exportPptx(deck)).toEqual(result);
  const back = figures.importPptx(result.data);
  expect(back.diagnostics).toEqual([]);
  expect(back.deck.slides[0]!.elements).toMatchObject([
    { type: "group", binding: { extension: smartArtExtension.id, data: { nodes: [{}, {}] } } },
    { type: "custom", extension: chartExtension.id, data: { series: [{ name: "件数", values: [2] }] } },
  ]);
});
