// @vitest-environment happy-dom

import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { disposeRenderedSlide } from "@ptica/renderer";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";
import { BAR_CHART_ID, barChartExtension } from "./index.ts";
import { barChartRenderExtension } from "./renderer.ts";

it("マスターのテーマ色を使い、同じデータの組み込み棒グラフと同じSVGを描く", () => {
  const deck = createEmptyDeck();
  const frame = createFrame(0, 0, 3600000, 2400000);
  const el = barChartExtension.model.createElement(
    BAR_CHART_ID,
    "custom",
    {
      title: "比較",
      seriesName: "計",
      points: [
        { label: "A", value: 3 },
        { label: "B", value: -2 },
      ],
    },
    frame,
  );
  const native = createChart("native", frame, chartFromTsv("項目\t計\nA\t3\nB\t-2", "bar", "比較"));
  const slide = createSlide("s", [el, native]);
  deck.masters = [
    {
      id: "m",
      name: "配色",
      theme: { ...deck.theme, colors: { ...deck.theme.colors, accent1: "F61372" } },
      background: slide.background,
      elements: [],
    },
  ];
  deck.masterLayouts = [{ id: "l", masterId: "m", name: "書式", background: slide.background, elements: [] }];
  slide.masterLayoutId = "l";
  deck.slides.push(slide);
  const sdk = createRenderSdk(officeRenderExtension, barChartRenderExtension);
  const view = sdk.renderSlide(sdk.storeDocument(deck), slide.id, { document });
  try {
    const svgs = view.querySelectorAll('svg[aria-label="比較"]');
    expect(svgs).toHaveLength(2);
    expect(svgs[0]!.outerHTML).toEqual(svgs[1]!.outerHTML);
    expect(svgs[0]!.querySelector('rect[fill="rgb(246 19 114)"]')).toBeTruthy();
  } finally {
    disposeRenderedSlide(view);
  }
});
