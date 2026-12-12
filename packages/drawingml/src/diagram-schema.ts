import Type, { type Static } from "typebox";
import { strictObject as object } from "./strict.ts";
import { xmlText } from "./xml-text.ts";

/** SmartArtの補助定義。名前空間を含めて保持し、ネイティブ出力時に現在のグラフと書式を重ねる。 */
export const SmartArtXml = Type.Cyclic(
  {
    SmartArtXml: object({
      name: xmlText(),
      namespace: xmlText(),
      attributes: Type.Record(Type.String(), xmlText()),
      children: Type.Array(Type.Union([xmlText(), Type.Ref("SmartArtXml")])),
    }),
  },
  "SmartArtXml",
);

const SmartArtConstraint = object({
  target: Type.String(),
  type: Type.Enum(["l", "t", "r", "b", "ctrX", "ctrY", "w", "h"]),
  reference: Type.Enum(["w", "h"]),
  factor: Type.Number(),
  value: Type.Optional(Type.Number()),
});
/** 原本のcompositeレイアウトが持つ制約。座標や配置比を実装側で推測しない。 */
export const SmartArtCompositeLayout = object({
  maxChildren: Type.Integer({ minimum: 1, maximum: 100 }),
  variants: Type.Array(
    object({
      count: Type.Integer({ minimum: 1, maximum: 100 }),
      aspect: Type.Number({ exclusiveMinimum: 0 }),
      constraints: Type.Array(SmartArtConstraint),
      slots: Type.Array(object({ shape: Type.String(), text: Type.String() })),
    }),
    { minItems: 1 },
  ),
});
export type SmartArtXml = Static<typeof SmartArtXml>;
export type SmartArtCompositeLayout = Static<typeof SmartArtCompositeLayout>;
