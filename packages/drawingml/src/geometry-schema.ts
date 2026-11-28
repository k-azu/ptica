import Type, { type Static } from "typebox";
import { PRESET_NAMES } from "./preset-names.ts";
import { strictObject as object } from "./strict.ts";
export const PresetGeometry = Type.Enum(PRESET_NAMES);
export type PresetGeometry = Static<typeof PresetGeometry>;
const GeometryToken = Type.String({ minLength: 1, maxLength: 128, pattern: "^([A-Za-z_][A-Za-z0-9_]*|[1-7]cd[248]|-?[0-9]+)$" });
const GeometryGuide = Type.Tuple([GeometryToken, Type.String({ minLength: 1, maxLength: 256 })]);
const GeometryCommand = Type.Union([
  Type.Tuple([Type.Literal("moveTo"), GeometryToken, GeometryToken]),
  Type.Tuple([Type.Literal("lnTo"), GeometryToken, GeometryToken]),
  Type.Tuple([Type.Literal("quadBezTo"), GeometryToken, GeometryToken, GeometryToken, GeometryToken]),
  Type.Tuple([Type.Literal("cubicBezTo"), GeometryToken, GeometryToken, GeometryToken, GeometryToken, GeometryToken, GeometryToken]),
  Type.Tuple([Type.Literal("arcTo"), GeometryToken, GeometryToken, GeometryToken, GeometryToken]),
  Type.Tuple([Type.Literal("close")]),
]);
/** DrawingMLの自由形状。ガイド式を保つので拡縮後も文字領域と接続位置が追従する。 */
export const CustomGeometry = object({
  adjustments: Type.Array(GeometryGuide, { maxItems: 1024 }),
  guides: Type.Array(GeometryGuide, { maxItems: 4096 }),
  handles: Type.Array(
    object({
      kind: Type.Union([Type.Literal("xy"), Type.Literal("polar")]),
      position: Type.Tuple([GeometryToken, GeometryToken]),
      controls: Type.Array(
        object({
          axis: Type.Union([Type.Literal("x"), Type.Literal("y"), Type.Literal("radius"), Type.Literal("angle")]),
          name: GeometryToken,
          min: GeometryToken,
          max: GeometryToken,
        }),
        { maxItems: 2 },
      ),
    }),
    { maxItems: 1024 },
  ),
  rect: Type.Tuple([GeometryToken, GeometryToken, GeometryToken, GeometryToken]),
  connections: Type.Array(Type.Tuple([GeometryToken, GeometryToken, GeometryToken]), { maxItems: 4096 }),
  paths: Type.Array(
    object({
      w: Type.Optional(Type.String({ pattern: "^[1-9][0-9]{0,14}$" })),
      h: Type.Optional(Type.String({ pattern: "^[1-9][0-9]{0,14}$" })),
      fill: Type.Optional(
        Type.Union([
          Type.Literal("norm"),
          Type.Literal("none"),
          Type.Literal("lighten"),
          Type.Literal("lightenLess"),
          Type.Literal("darken"),
          Type.Literal("darkenLess"),
        ]),
      ),
      stroke: Type.Optional(Type.String({ pattern: "^(true|false|0|1)$" })),
      extrusionOk: Type.Optional(Type.String({ pattern: "^(true|false|0|1)$" })),
      commands: Type.Array(GeometryCommand, { minItems: 1, maxItems: 16384 }),
    }),
    { minItems: 1, maxItems: 1024 },
  ),
});
export type CustomGeometry = Static<typeof CustomGeometry>;
