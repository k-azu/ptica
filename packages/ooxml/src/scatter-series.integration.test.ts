import { type ChartElement, createChart } from "@ptica/extension-chart";
import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { exportPptx, exportPptxParts, importPptx } from "@ptica/extension-office/pptx";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

it("外部XMLの系列別X値を保持し、編集可能なワークブックにも別の列を出力する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "scatter",
        title: "",
        categories: ["1", "2", "3"],
        xValues: [1, 2, 3],
        series: [{ name: "甲", values: [10, 11, 12], color: { kind: "rgb", value: "FF0000" } }],
      }),
    ]),
  );
  const parts = Object.fromEntries(exportPptxParts(deck).data);
  const num = (values: number[]) =>
    `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="3"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:numLit>`;
  const ser = (i: number, name: string, xs: number[], ys: number[]) =>
    `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${name}</c:v></c:tx><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:xVal>${num(xs)}</c:xVal><c:yVal>${num(ys)}</c:yVal></c:ser>`;
  parts["ppt/charts/chart1.xml"] = String(parts["ppt/charts/chart1.xml"]).replace(
    /<c:scatterChart>.*?<\/c:scatterChart>/,
    `<c:scatterChart><c:scatterStyle val="marker"/>${ser(0, "甲", [1, 2, 3], [10, 11, 12])}${ser(1, "乙", [9, 8, 7], [20, 21, 22])}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>`,
  );
  const imported = importPptx(
    zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))),
  );
  expect(imported.diagnostics).toEqual([]);
  const chart = (imported.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(chart.xValues).toEqual([1, 2, 3]);
  expect(chart.series[1]!.xValues).toEqual([9, 8, 7]);
  expect(chart.series[1]!.values).toEqual([20, 21, 22]);
  expect(loadDocument(saveDocument(imported.deck, {})).deck).toEqual(imported.deck);
  const output = exportPptx(imported.deck),
    files = unzipSync(output.data);
  expect(exportPptx(imported.deck).data).toEqual(output.data);
  const xml = strFromU8(files["ppt/charts/chart1.xml"]!);
  expect(xml).toContain("<c:xVal><c:numRef><c:f>Sheet1!$E$2:$E$4</c:f>");
  const workbook = unzipSync(files["ppt/embeddings/chart1.xlsx"]!);
  expect(strFromU8(workbook["xl/worksheets/sheet1.xml"]!)).toContain('<c r="E2"><v>9</v></c>');
  expect((importPptx(output.data).deck.slides[0]!.elements[0] as ChartElement).data).toEqual(chart);
});
