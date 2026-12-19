import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx } from "../../../tests/fixtures/office-sdk.ts";
import { chartDeck } from "../examples/chart-deck.ts";
import { CHART_STYLE } from "./chart.ts";

it("グラフのデータキャッシュと編集用ワークブックを決定的に出力する", async () => {
  const deck = chartDeck(),
    first = await exportPptx(deck),
    second = await exportPptx(deck);
  expect(first.data).toEqual(second.data);
  const files = unzipSync(first.data);
  expect(strFromU8(files["ppt/charts/chart1.xml"]!)).toContain("<c:barChart>");
  expect(strFromU8(files["ppt/charts/chart2.xml"]!)).toContain("<c:lineChart>");
  expect(strFromU8(files["ppt/charts/chart3.xml"]!)).toContain("<c:pieChart>");
  const workbook = unzipSync(files["ppt/embeddings/chart1.xlsx"]!);
  expect(strFromU8(workbook["xl/worksheets/sheet1.xml"]!)).toContain('<c r="C2"><v>-2</v></c>');
  expect(strFromU8(files["ppt/charts/_rels/chart1.xml.rels"]!)).toContain("../embeddings/chart1.xlsx");
  expect(strFromU8(files["ppt/slides/slide4.xml"]!)).toContain('prst="bentConnector3"');
  expect(first.diagnostics.filter((d) => d.code === "chart-layout-approximation")).toHaveLength(3);
});

it("PowerPointの既定値に頼らず、描画と同じ文字の大きさ・色・線と負の値の塗りを明示する", async () => {
  const files = unzipSync((await exportPptx(chartDeck())).data);
  const bar = strFromU8(files["ppt/charts/chart1.xml"]!),
    line = strFromU8(files["ppt/charts/chart2.xml"]!);
  // 負の値の棒は、指定がないとPowerPointが白抜きで描く。
  expect(bar.match(/<c:invertIfNegative val="0"\/>/g)?.length).toBe(bar.match(/<c:ser>/g)?.length);
  expect(bar).toContain(`<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${CHART_STYLE.textSize}" b="0">`);
  expect(bar).toContain('<c:gapWidth val="150"/><c:overlap val="0"/>');
  expect(bar).toContain(`<c:majorGridlines><c:spPr><a:ln w="${CHART_STYLE.gridWidth}"`);
  expect(line).toContain(`<a:ln w="${CHART_STYLE.lineWidth}" cap="rnd">`);
  expect(line).toContain(`<c:size val="${CHART_STYLE.markerSize}"/>`);
});
