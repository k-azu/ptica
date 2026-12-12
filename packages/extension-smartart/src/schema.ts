import { strictObject as object, xmlText } from "@ptica/drawingml";
import { SmartArtCompositeLayout, SmartArtXml } from "@ptica/drawingml/diagram";
import Type, { type Static } from "typebox";

/** 解決済みの図形・本文と、ネイティブなデータ点を結ぶSmartArtのグラフ。配列順が兄弟の順序。 */
const SmartArtModelId = Type.String({
  pattern: "^(?:[0-9]{1,10}|\\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\\})$",
});
export const DiagramData = object({
  layoutId: xmlText(),
  rootModelId: SmartArtModelId,
  nodes: Type.Array(
    object({
      modelId: SmartArtModelId,
      shapePresentationId: SmartArtModelId,
      textPresentationId: SmartArtModelId,
    }),
    { minItems: 1, maxItems: 100 },
  ),
  layout: SmartArtCompositeLayout,
  source: object({ data: SmartArtXml, layout: SmartArtXml, colors: SmartArtXml, style: SmartArtXml }),
});

export type DiagramData = Static<typeof DiagramData>;
