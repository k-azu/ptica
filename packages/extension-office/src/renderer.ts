import { CHART_ID } from "@ptica/extension-chart";
import { chartRenderExtension } from "@ptica/extension-chart/renderer";
import { smartArtTextIds } from "@ptica/extension-smartart";
import {
  CustomRendererRegistry,
  createSlideView as createBasicView,
  type RenderOptions,
  renderSlide as renderBasic,
} from "@ptica/renderer";
import { prepareCustomAssetSelection as prepareSelection } from "@ptica/renderer/adapter";
import type { RenderExtension } from "@ptica/sdk/render";
import type { Deck, Slide } from "./app-api.ts";
import { validateDeck } from "./app-api.ts";
import { officeExtension } from "./index.ts";

/** The renderers of the elements that the Office extension adds, for officeExtension in a host that renders slides. */
export function createOfficeRenderers(): CustomRendererRegistry {
  return CustomRendererRegistry.combine(chartRenderExtension.renderers);
}
/** The Office extension for createRenderSdk: officeExtension with the renderers of charts and the text of SmartArt. */
export const officeRenderExtension = {
  ...officeExtension,
  renderers: chartRenderExtension.renderers,
  diagramTextIds: smartArtTextIds,
} satisfies RenderExtension;
/**
 * The options with which the functions of this entry and officeCanvasOptions draw Office documents without an SDK.
 * They add the chart renderers when the given ones have none, so these functions draw charts on their own. An SDK
 * takes its renderers only from its extensions: give officeExtension the result of createOfficeRenderers.
 */
export function officeOptions(options: RenderOptions): RenderOptions {
  const custom = options.customRenderers;
  return {
    ...options,
    validateDocument: validateDeck,
    customRenderers: !custom
      ? chartRenderExtension.renderers
      : custom.get(CHART_ID)
        ? custom
        : CustomRendererRegistry.combine(custom, chartRenderExtension.renderers),
    diagramTextIds: (group) => options.diagramTextIds?.(group) ?? smartArtTextIds(group),
  };
}
export function createSlideView(options: RenderOptions = {}) {
  return createBasicView(officeOptions(options));
}
export function renderSlide(deck: Deck, slide: Slide, options: RenderOptions = {}) {
  return renderBasic(deck, slide, officeOptions(options));
}

export function prepareCustomAssetSelection(
  deck: Deck,
  images: Record<string, Uint8Array>,
  options: RenderOptions,
  ids?: ReadonlySet<string>,
) {
  return prepareSelection(deck, images, officeOptions(options), ids);
}
export function prepareCustomAssets(deck: Deck, images: Record<string, Uint8Array>, options: RenderOptions = {}) {
  return prepareCustomAssetSelection(deck, images, options);
}

export { renderChart } from "@ptica/extension-chart/renderer";
export * from "@ptica/renderer/adapter";

import * as standard from "@ptica/renderer/adapter";
export function exportPdf(deck: Deck, options: RenderOptions & { includeHidden?: boolean } = {}) {
  return standard.exportPdf(deck, { ...options, ...officeOptions(options) });
}
export function renderSlidePng(deck: Deck, slideId: string, options: RenderOptions = {}) {
  return standard.renderSlidePng(deck, slideId, officeOptions(options));
}
export function renderElementsPng(deck: Deck, ids: string[], options: RenderOptions = {}) {
  return standard.renderElementsPng(deck, ids, officeOptions(options));
}
export function createPrintDocument(deck: Deck, options: standard.PrintDocumentOptions = {}) {
  return standard.createPrintDocument(deck, { ...options, ...officeOptions(options) });
}
export function printDeck(deck: Deck, options: standard.PrintDocumentOptions = {}) {
  return standard.printDeck(deck, { ...options, ...officeOptions(options) });
}
