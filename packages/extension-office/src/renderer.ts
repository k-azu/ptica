import { chartRenderExtension } from "@ptica/extension-chart/renderer";
import { smartArtTextIds } from "@ptica/extension-smartart";
import type { RenderExtension } from "@ptica/sdk/render";
import type { Deck } from "./app-api.ts";
import { officeExtension } from "./index.ts";

/** The Office extension for createRenderSdk: officeExtension with the renderers of charts and the text of SmartArt. */
export const officeRenderExtension: typeof officeExtension & {
  [K in "renderers" | "diagramTextIds"]-?: Exclude<RenderExtension<Deck>[K], undefined>;
} = {
  ...officeExtension,
  renderers: chartRenderExtension.renderers,
  diagramTextIds: smartArtTextIds,
};
