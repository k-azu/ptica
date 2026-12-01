import Type, { type Static } from "typebox";
import { Angle } from "./frame-schema.ts";
import { Color, percent } from "./schema.ts";
import { strictObject as object } from "./strict.ts";

/** 上下左右から内側への距離。DrawingMLの相対矩形。 */
export const RelativeRect = object({
  left: percent(-2147483648, 2147483647),
  top: percent(-2147483648, 2147483647),
  right: percent(-2147483648, 2147483647),
  bottom: percent(-2147483648, 2147483647),
});
const gradientFields = {
  kind: Type.Literal("gradient"),
  angle: Angle,
  /** 方向ベクトルを塗りの基準矩形の幅・高さで拡縮する。 */
  scaled: Type.Boolean(),
  /** 位置順に描く。同じ位置の分岐点は配列順を保つ。 */
  stops: Type.Array(object({ position: percent(0, 100000), color: Color }), { minItems: 2, maxItems: 256 }),
};
const circle = object({ kind: Type.Literal("circle"), focus: RelativeRect });
export const BasicGradientFill = object({ ...gradientFields, path: Type.Optional(circle) });
export const GradientFill = object({
  ...gradientFields,
  /** 省略時は図形全体。負の距離で図形の外まで基準矩形を広げる。 */
  tileRect: Type.Optional(RelativeRect),
  /** 隣接するタイルを指定の軸で交互に反転する。省略時はnone。 */
  flip: Type.Optional(Type.Enum(["none", "x", "y", "xy"])),
  /** 省略時はtrue。falseの固定方向は保持・出力するが、描画は未対応。 */
  rotWithShape: Type.Optional(Type.Boolean()),
  /**
   * 省略時は線形。指定すると angle・scaled を使わず、焦点の矩形（上下左右からの内側への距離）から外側へ広がる。
   * 位置0の分岐点が焦点の色。
   */
  path: Type.Optional(
    object({
      kind: Type.Union([Type.Literal("circle"), Type.Literal("rect"), Type.Literal("shape")]),
      /** 負の値や100%を超える値で、焦点を図形の外に置ける（Office 2007の既定のテーマが使う）。 */
      focus: RelativeRect,
    }),
  ),
});
export type GradientFill = Static<typeof GradientFill>;
export type BasicGradientFill = Static<typeof BasicGradientFill>;

/** 基本編集の範囲外のタイルと回転指定を外し、非円形パスは元の分岐点を持つ線形に近似する。 */
export function basicGradient(value: GradientFill): GradientFill {
  const { path, tileRect, flip, rotWithShape, ...linear } = value;
  let basicPath = path?.kind === "circle" ? path : undefined;
  if (basicPath) {
    const { left, right, top, bottom } = basicPath.focus;
    if (left + right !== 100000 || top + bottom !== 100000) {
      const x = Math.round((100000 + left - right) / 2),
        y = Math.round((100000 + top - bottom) / 2);
      basicPath = { kind: "circle", focus: { left: x, right: 100000 - x, top: y, bottom: 100000 - y } };
    }
  }
  if (!tileRect && !flip && rotWithShape === undefined && basicPath === path) return value;
  return basicPath ? { ...linear, path: basicPath } : linear;
}
