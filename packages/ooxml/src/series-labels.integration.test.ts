import { chartSeriesLabels } from "@ptica/drawingml/chart";
import { type ChartElement, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, validateDeck } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../tests/fixtures/office-sdk.ts";

it("系列別の指定・明示的な非表示・全体からの継承を原本XMLから保持する", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme", value: "accent1" } as const;
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 6000000, 4000000), {
        kind: "bar",
        title: "",
        categories: ["項目"],
        series: [
          { name: "甲", values: [10], color },
          { name: "乙", values: [20], color },
        ],
      }),
    ]),
  );
  const parts = (await exportPptxParts(deck)).data;
  let series = 0;
  const xml = String(parts.get("ppt/charts/chart1.xml"))
    .replaceAll(
      '<c:invertIfNegative val="0"/>',
      (match) =>
        match +
        (++series === 1
          ? '<c:dLbls><c:showLegendKey val="1"/><c:showCatName val="1"/><c:showSerName val="1"/><c:separator>|</c:separator></c:dLbls>'
          : '<c:dLbls><c:delete val="1"/></c:dLbls>'),
    )
    .replace("<c:gapWidth", '<c:dLbls><c:showVal val="1"/></c:dLbls><c:gapWidth');
  parts.set("ppt/charts/chart1.xml", xml);
  const result = importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
  const chart = (result.deck.slides[0]!.elements[0] as ChartElement).data;
  expect(chart.dataLabels).toEqual({ value: true, category: false, percent: false });
  expect(chartSeriesLabels(chart, chart.series[0])).toEqual({
    value: true,
    category: true,
    percent: false,
    seriesName: true,
    legendKey: true,
    separator: "|",
  });
  expect(chartSeriesLabels(chart, chart.series[1])).toBeUndefined();
  expect(chart.series[1]!.dataLabels).toBeNull();
  expect(result.diagnostics.filter((d) => d.code === "approximated-chart-labels")).toEqual([]);
  expect(validateDeck(result.deck)).toEqual([]);
  const again = importPptx((await exportPptx(result.deck)).data);
  expect((again.deck.slides[0]!.elements[0] as ChartElement).data).toEqual(chart);
});
