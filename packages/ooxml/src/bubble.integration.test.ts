import { type ChartElement, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, validateDeck } from "@ptica/extension-office/model";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { bubbleDeck } from "../examples/bubble-deck.ts";

it("外部XMLのサイズ・倍率・対応量・負の表示・立体設定を保持してネイティブに出力する", async () => {
  const parts = Object.fromEntries((await exportPptxParts(bubbleDeck())).data);
  parts["ppt/charts/chart1.xml"] = String(parts["ppt/charts/chart1.xml"])
    .replace(
      /<c:bubbleSize>[\s\S]*?<\/c:bubbleSize>/,
      '<c:bubbleSize><c:numLit><c:ptCount val="3"/><c:pt idx="2"><c:v>-9</c:v></c:pt><c:pt idx="0"><c:v>25</c:v></c:pt><c:pt idx="1"><c:v>0</c:v></c:pt></c:numLit></c:bubbleSize>',
    )
    .replace('<c:bubble3D val="0"/>', '<c:bubble3D val="1"/>')
    .replace('<c:invertIfNegative val="0"/>', '<c:invertIfNegative val="1"/>')
    .replace('<c:bubbleScale val="100"/>', '<c:bubbleScale val="250"/>')
    .replace('<c:sizeRepresents val="area"/>', '<c:sizeRepresents val="w"/>')
    .replace('<c:showNegBubbles val="0"/>', '<c:showNegBubbles val="1"/>');
  const imported = importPptx(
    zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))),
  );
  const chart = (imported.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(chart).toMatchObject({
    kind: "bubble",
    xValues: [0.7, 1.8, 2.6],
    bubbleScale: 250,
    bubbleSizeRepresents: "w",
    showNegativeBubbles: true,
    series: [{ values: [2.7, 3.2, 0.8], bubbleSizes: [25, 0, -9], bubble3D: true, bubbleInvertIfNegative: true }],
  });
  expect(imported.diagnostics.map((d) => d.code)).toEqual(["approximated-bubble-rendering"]);
  expect(validateDeck(imported.deck)).toEqual([]);
  expect(loadDocument(officeSdk.saveDocument(imported.deck, {})).deck).toEqual(imported.deck);
  const output = await exportPptx(imported.deck),
    files = unzipSync(output.data);
  expect((await exportPptx(imported.deck)).data).toEqual(output.data);
  const xml = strFromU8(files["ppt/charts/chart1.xml"]!);
  expect(xml).toContain("<c:bubbleChart>");
  expect(xml).not.toContain("<c:scatterChart>");
  expect(xml).toContain('<c:bubbleScale val="250"/><c:showNegBubbles val="1"/><c:sizeRepresents val="w"/>');
  expect((importPptx(output.data).deck.slides[0]!.elements[0] as ChartElement).data).toEqual(chart);
});

it.each([
  ["<c:invertIfNegative/>", true],
  ['<c:invertIfNegative val="0"/>', false],
  ["", undefined],
] as const)("真偽値の属性省略と要素省略を区別する: %s", async (invert, expected) => {
  const parts = Object.fromEntries((await exportPptxParts(bubbleDeck())).data);
  parts["ppt/charts/chart1.xml"] = String(parts["ppt/charts/chart1.xml"])
    .replace('<c:invertIfNegative val="0"/>', invert)
    .replace('<c:bubble3D val="0"/>', "<c:bubble3D/>")
    .replace('<c:showNegBubbles val="0"/>', "<c:showNegBubbles/>")
    .replace("<c:bubbleScale", "<c:dLbls><c:showBubbleSize/></c:dLbls><c:bubbleScale");
  const imported = importPptx(
    zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))),
  );
  const chart = (imported.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(chart.series[0]!.bubbleInvertIfNegative).toBe(expected);
  expect(chart.series[0]!.bubble3D).toBe(true);
  expect(chart.showNegativeBubbles).toBe(true);
  expect(chart.dataLabels).toMatchObject({ bubbleSize: true });
  const output = await exportPptx(imported.deck);
  expect((importPptx(output.data).deck.slides[0]!.elements[0] as ChartElement).data).toEqual(chart);
});

it("大きさだけのラベルと、系列別X値・サイズを編集用ワークブックの別列に保持する", async () => {
  const deck = bubbleDeck(),
    chart = (deck.slides[0]!.elements[0] as ChartElement).data;
  chart.series.push({
    name: "系列2",
    values: [1, 2, 3],
    xValues: [8, 9, 10],
    bubbleSizes: [2, 3, 4],
    color: { kind: "rgb", value: "FF0000" },
    bubble3D: true,
  });
  chart.dataLabels = { value: false, category: false, percent: false, bubbleSize: true, numberFormat: "0.0" };
  const files = unzipSync((await exportPptx(deck)).data),
    xml = strFromU8(files["ppt/charts/chart1.xml"]!);
  expect(xml).toContain('<c:showBubbleSize val="1"/>');
  expect(xml).toContain("<c:bubbleSize><c:numRef><c:f>Sheet1!$G$2:$G$4</c:f>");
  const worksheet = strFromU8(unzipSync(files["ppt/embeddings/chart1.xlsx"]!)["xl/worksheets/sheet1.xml"]!);
  expect(worksheet).toContain('<c r="E2"><v>8</v></c>');
  expect(worksheet).toContain('<c r="G2"><v>2</v></c>');
  expect((importPptx((await exportPptx(deck)).data).deck.slides[0]!.elements[0] as ChartElement).data).toEqual(chart);
});

it("10系列でZ列を超えてもX・Y・大きさの参照とワークブックを一致させる", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("bubble", createFrame(0, 0, 5000000, 3000000), {
        kind: "bubble",
        title: "",
        categories: ["1"],
        xValues: [1],
        series: Array.from({ length: 10 }, (_, i) => ({
          name: `系列${i + 1}`,
          values: [i + 1],
          xValues: [i + 2],
          bubbleSizes: [i + 3],
          color: { kind: "theme", value: "accent1" },
        })),
      }),
    ]),
  );
  const files = unzipSync((await exportPptx(deck)).data),
    xml = strFromU8(files["ppt/charts/chart1.xml"]!);
  expect(xml).toContain("Sheet1!$AE$2:$AE$2");
  expect(xml).not.toContain("Sheet1!$_$");
  expect(strFromU8(unzipSync(files["ppt/embeddings/chart1.xlsx"]!)["xl/worksheets/sheet1.xml"]!)).toContain('<c r="AE2"><v>12</v></c>');
  expect((importPptx((await exportPptx(deck)).data).deck.slides[0]!.elements[0] as ChartElement).data.series.at(-1)!.bubbleSizes).toEqual([
    12,
  ]);
});
