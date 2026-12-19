import type { ChartElement } from "@ptica/extension-chart";
import { validateDeck } from "@ptica/extension-office/model";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { CHART_KINDS, chartKindsDeck } from "../examples/chart-kinds-deck.ts";

it.each(CHART_KINDS.map(([name], i) => [name, i] as const))("%sのグラフを決定的に出力し、取り込みで同じデータに戻す", async (_, i) => {
  const deck = chartKindsDeck();
  deck.slides = [deck.slides[i]!];
  expect(validateDeck(deck)).toEqual([]);
  const result = await exportPptx(deck);
  expect(result.diagnostics.map((d) => d.code)).toEqual(["chart-layout-approximation"]);
  expect((await exportPptx(deck)).data).toEqual(result.data);
  const imported = importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  expect((imported.deck.slides[0]!.elements[0] as ChartElement).data).toEqual((deck.slides[0]!.elements[0] as ChartElement).data);
});

it("第2軸の系列は別の値の軸の組に書き、散布図のX値は編集用ワークブックの1列目に数で書く", async () => {
  const files = unzipSync((await exportPptx(chartKindsDeck())).data);
  const charts = Object.keys(files)
    .filter((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p))
    .sort((a, b) => Number(a.match(/\d+/)![0]) - Number(b.match(/\d+/)![0]))
    .map((p) => strFromU8(files[p]!));
  expect(charts[0]).toMatch(/<c:lineChart>.*<c:axId val="3"\/><c:axId val="4"\/><\/c:lineChart>/);
  expect(charts[0]).toContain('<c:axPos val="r"/>');
  const workbook = Object.keys(files).filter((p) => p.endsWith(".xlsx"));
  expect(workbook.length).toBe(CHART_KINDS.length);
  const scatter = CHART_KINDS.findIndex(([name]) => name === "散布図");
  expect(charts[scatter]).toContain("<c:xVal><c:numRef>");
});

it.each(["bar", "line", "area"] as const)("%sの明示的なclusteredを標準のOOXMLの重ね方で出力する", async (kind) => {
  const { chartXml } = await import("./chart.ts");
  const chart = { ...CHART_KINDS[5]![1], kind, grouping: "clustered" as const };
  const xml = chartXml(chart);
  expect(xml).toContain(`<c:grouping val="${kind === "bar" ? "clustered" : "standard"}"/>`);
  if (kind === "bar") expect(xml).toContain('<c:overlap val="0"/>');
});

it("横棒の第2軸は上側の値軸を使い、100%積み上げは両方の軸に百分率を指定する", async () => {
  const { chartXml } = await import("./chart.ts");
  const chart = structuredClone(CHART_KINDS[3]![1]);
  chart.series[1]!.secondaryAxis = true;
  const xml = chartXml(chart);
  expect(xml).toMatch(/<c:catAx><c:axId val="3"\/>.*?<c:axPos val="r"\/>/);
  expect(xml).toMatch(/<c:valAx><c:axId val="4"\/>.*?<c:axPos val="t"\/>.*?<c:numFmt formatCode="0%"/);
});
