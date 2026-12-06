// @vitest-environment happy-dom

import { BAR_CHART_ID, barChartExtension } from "@ptica/extension-bar-chart";
import { createBarChartRenderers } from "@ptica/extension-bar-chart/renderer";
import { barChartUi } from "@ptica/extension-bar-chart/ui";
import { officeExtension } from "@ptica/extension-office";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { importPptx } from "@ptica/extension-office/pptx";
import { createOfficeRenderers } from "@ptica/extension-office/renderer";
import { createSlideSdk } from "@ptica/sdk";
import { expect, it, vi } from "vitest";
import { playgroundExtensions } from "./extensions.ts";
import { createPlayground } from "./playground.ts";

it("Playgroundの書式パネルで棒グラフを編集し、ダウンロードしたPPTXから同じ系列を読める", async () => {
  Object.defineProperty(document, "fonts", { configurable: true, value: Object.assign(new EventTarget(), { ready: Promise.resolve() }) });
  expect(playgroundExtensions().sdk.extensions.definition(BAR_CHART_ID)).toBeUndefined();
  // 棒グラフのモデル・描画・PPTXの書き手は、SDKへ拡張として登録するだけで画面とダウンロードに反映する。
  const options = {
    sdk: createSlideSdk(
      { ...officeExtension, renderers: createOfficeRenderers() },
      { ...barChartExtension, renderers: createBarChartRenderers() },
    ),
    uiExtensions: [barChartUi],
  };
  const chart = options.sdk.extensions.createElement(
    BAR_CHART_ID,
    "chart",
    {
      title: "販売量",
      seriesName: "実績",
      points: [
        { label: "前期", value: 2 },
        { label: "今期", value: 9 },
      ],
    },
    createFrame(0, 0, 3000000, 2000000),
  );
  const deck = { ...createEmptyDeck(), slides: [createSlide("s", [chart])] };
  const root = document.createElement("div");
  document.body.append(root);
  const pg = createPlayground(root, { deck, ...options });
  const download = vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:ptica");
  const click = vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    pg.canvas.select(["chart"]);
    const input = () => root.querySelector<HTMLInputElement>('input[aria-label="前期"]')!;
    expect(input().valueAsNumber).toBe(2);
    input().value = "";
    input().dispatchEvent(new Event("change", { bubbles: true }));
    expect(pg.canvas.editor.canUndo).toBe(false);
    input().value = "-4.5";
    input().dispatchEvent(new Event("change", { bubbles: true }));
    expect(pg.canvas.editor.canUndo).toBe(true);
    expect(root.querySelector('.pg-canvas svg[aria-label="販売量"]')).toBeTruthy();
    await pg.downloadPptx();
    expect(click, root.querySelector(".pg-status")?.textContent ?? "").toHaveBeenCalledOnce();
    const bytes = new Uint8Array(await (download.mock.calls[0]![0] as Blob).arrayBuffer());
    expect(importPptx(bytes).deck.slides[0]!.elements[0]).toMatchObject({
      type: "custom",
      extension: "ptica.chart",
      data: { series: [{ values: [-4.5, 9] }] },
    });
    expect(pg.canvas.editor.undo()?.ok).toBe(true);
    expect(pg.canvas.editor.deck).toEqual(deck);
  } finally {
    pg.dispose();
    root.remove();
    vi.restoreAllMocks();
  }
});

it.each([
  [undefined, true],
  [[], false],
  [[BAR_CHART_ID], true],
] as const)("棒グラフの挿入ボタンは既定で表示し、指定時は一覧に従う（%j）", (ids, show) => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const root = document.createElement("div");
  const pg = createPlayground(root, {
    deck,
    sdk: createSlideSdk(
      { ...officeExtension, renderers: createOfficeRenderers() },
      { ...barChartExtension, renderers: createBarChartRenderers() },
    ),
    uiExtensions: [barChartUi],
    ...(ids && { toolbarInsertions: ids }),
  });
  try {
    const button = [...root.querySelectorAll("button")].find((b) => b.textContent === barChartUi.label);
    expect(!!button).toBe(show);
    button?.click();
    expect(pg.canvas.editor.deck.slides[0]!.elements).toHaveLength(show ? 1 : 0);
  } finally {
    pg.dispose();
  }
});
