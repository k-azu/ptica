import Type, { type Static } from "typebox";
import { strictObject as object } from "./strict.ts";

/** スライドの最大辺（56in）。 */
export const MAX_LENGTH_EMU = 51206400;

/** 座標（EMU）。スライドの外側も表現できるように負の値を許す。 */
export const Coordinate = Type.Integer({
  minimum: -MAX_LENGTH_EMU * 4,
  maximum: MAX_LENGTH_EMU * 4,
  description: "EMU (1 in = 914400, 1 pt = 12700)",
});
/** 長さ（EMU）。 */
export const Length = Type.Integer({ minimum: 0, maximum: MAX_LENGTH_EMU, description: "EMU (1 in = 914400, 1 pt = 12700)" });
/** 角度。1/60000 度。時計回り。 */
export const Angle = Type.Integer({ minimum: 0, maximum: 21599999, description: "Clockwise rotation in 1/60000 degree" });

export const Frame = object({
  x: Coordinate,
  y: Coordinate,
  cx: Length,
  cy: Length,
  rot: Angle,
  flipH: Type.Boolean(),
  flipV: Type.Boolean(),
});

export type Frame = Static<typeof Frame>;
export type Angle = Static<typeof Angle>;
export type Coordinate = Static<typeof Coordinate>;
export type Length = Static<typeof Length>;
