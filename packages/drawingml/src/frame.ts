import type { Frame } from "./frame-schema.ts";

export * from "./frame-schema.ts";

export const EMU_PER_INCH = 914400;
export const EMU_PER_POINT = 12700;

/** インチをEMUの整数に変換する。 */
export const inches = (n: number): number => Math.round(n * EMU_PER_INCH);
/** ポイントをEMUの整数に変換する。 */
export const points = (n: number): number => Math.round(n * EMU_PER_POINT);
/** 度を 1/60000 度の整数に変換する。0以上360未満に正規化する。 */
export const degrees = (n: number): number => ((Math.round(n * 60000) % 21600000) + 21600000) % 21600000;

export function createFrame(x: number, y: number, cx: number, cy: number): Frame {
  return { x, y, cx, cy, rot: 0, flipH: false, flipV: false };
}
