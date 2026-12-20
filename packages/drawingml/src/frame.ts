import type { Frame } from "./frame-schema.ts";

export * from "./frame-schema.ts";

export const EMU_PER_INCH = 914400;
export const EMU_PER_POINT = 12700;

/** インチをEMUの整数に変換する。 */
export const inches = (n: number): number => Math.round(n * EMU_PER_INCH);
/** ポイントをEMUの整数に変換する。 */
export const points = (n: number): number => Math.round(n * EMU_PER_POINT);
/** Brings an angle in 1/60000 degree into [0, 21600000). */
export function normalizeAngle(rot: number): number {
  return ((rot % 21600000) + 21600000) % 21600000;
}
/** Converts degrees to an integer angle in 1/60000 degree, in [0, 21600000). */
export const degrees = (n: number): number => normalizeAngle(Math.round(n * 60000));

export function createFrame(x: number, y: number, cx: number, cy: number): Frame {
  return { x, y, cx, cy, rot: 0, flipH: false, flipV: false };
}
