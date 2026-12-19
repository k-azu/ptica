// @vitest-environment happy-dom

import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeRenderExtension } from "@ptica/extension-office/renderer";
import { createRenderSdk } from "@ptica/sdk/render";
import { expect, it } from "vitest";
import { renderSlide as basic, disposeRenderedSlide, prepareCustomAssets } from "./basic.ts";

it("同じ文書を標準の表示でグラフとして描画し、基本の表示では登録した描画器だけを使う", async () => {
  Object.defineProperty(document, "fonts", { configurable: true, value: { ready: Promise.resolve() } });
  const deck = createEmptyDeck();
  const slide = createSlide("s", [createChart("c", createFrame(0, 0, 2000000, 2000000), chartFromTsv("項目\t件数\n甲\t1", "bar"))]);
  deck.slides.push(slide);
  const sdk = createRenderSdk(officeRenderExtension);
  const standard = sdk.renderSlide(sdk.storeDocument(deck), slide.id);
  expect(standard.querySelector('[data-element-id="c"] svg')).not.toBeNull();
  const minimal = basic(deck, slide, { onCustomRenderWarning: () => {} });
  expect(minimal.querySelector('[data-element-id="c"] svg')).toBeNull();
  expect((await prepareCustomAssets(deck, {}, sdk.renderOptions({ document }))).diagnostics).toEqual([]);
  disposeRenderedSlide(standard);
  disposeRenderedSlide(minimal);
});
