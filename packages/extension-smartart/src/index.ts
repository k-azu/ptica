import { ExtensionRegistry } from "@ptica/core/app-api";
import { SMART_ART_ID, smartArtModel, smartArtTextIds } from "./binding.ts";
import { diagramBindingReader } from "./read-smartart.ts";
import { groupWriter } from "./write-smartart.ts";

export { bindSmartArt, readSmartArt, SMART_ART_ID, type SmartArt, smartArtTextIds } from "./binding.ts";
export * from "./smartart.ts";
export { smartArtCompositeFrames } from "./smartart-layout.ts";
export { createVennDiagram, VENN_LAYOUT_ID } from "./venn.ts";

/**
 * The SmartArt extension for createSlideSdk. The Office extension includes it. SmartArt is drawn as the shapes of its
 * group, so the extension has no renderers.
 */
export const smartArtExtension = {
  id: SMART_ART_ID,
  model: new ExtensionRegistry(smartArtModel),
  diagramTextIds: smartArtTextIds,
  import: { diagramBindingReader },
  export: { groupWriter },
};
