import { type Color, type Fill, resolveColor, sameJson, type Theme } from "@ptica/core/engine";
import { OPAQUE } from "./units.ts";

export type GradientStop = Extract<Fill, { kind: "gradient" }>["stops"][number];
/** 移動・追加の後の分岐点と、対象の分岐点の新しい番号。 */
export interface StopEdit {
  stops: GradientStop[];
  index: number;
}

const channels = (color: Color, theme: Theme): number[] => {
  const hex = resolveColor(color, theme);
  return [0, 2, 4].map((at) => Number.parseInt(hex.slice(at, at + 2), 16));
};

/** 分岐点の間の色。描画と同じsRGBで補間し、両端が同じ色ならテーマ参照を保つ。 */
export function stopColorAt(stops: readonly GradientStop[], position: number, theme: Theme): Color {
  const after = stops.findIndex((stop) => stop.position >= position);
  if (after === 0) return stops[0]!.color;
  if (after < 0) return stops.at(-1)!.color;
  const left = stops[after - 1]!,
    right = stops[after]!;
  if (right.position === position || sameJson(left.color, right.color)) return right.color;
  const ratio = (position - left.position) / (right.position - left.position);
  const mix = (from: number, to: number) => Math.round(from + (to - from) * ratio);
  const to = channels(right.color, theme);
  const value = channels(left.color, theme)
    .map((channel, i) => mix(channel, to[i]!).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
  const alpha = mix(left.color.alpha ?? OPAQUE, right.color.alpha ?? OPAQUE);
  return { kind: "rgb", value, ...(alpha < OPAQUE ? { alpha } : {}) };
}

/** 見た目を変えないよう、その位置の補間色で分岐点を足す。 */
export function insertStop(stops: readonly GradientStop[], position: number, theme: Theme): StopEdit {
  const found = stops.findIndex((stop) => stop.position > position);
  const index = found < 0 ? stops.length : found;
  return { stops: stops.toSpliced(index, 0, { position, color: stopColorAt(stops, position, theme) }), index };
}

/** 最も広い区間の中央。位置を指定しない追加（キーボードの操作）で使う。 */
export function widestGapCenter(stops: readonly GradientStop[]): number {
  let index = 0;
  for (let i = 1; i < stops.length - 1; i++)
    if (stops[i + 1]!.position - stops[i]!.position > stops[index + 1]!.position - stops[index]!.position) index = i;
  return Math.round((stops[index]!.position + stops[index + 1]!.position) / 2);
}

/** 同じ位置の分岐点は、到達した側に留める。追い越すまで前後を入れ替えない。 */
export function moveStop(stops: readonly GradientStop[], index: number, position: number): StopEdit {
  const moved = stops[index]!;
  const others = stops.toSpliced(index, 1);
  const found = others.findIndex((stop) => (position > moved.position ? stop.position >= position : stop.position > position));
  const next = found < 0 ? others.length : found;
  return { stops: others.toSpliced(next, 0, { ...moved, position }), index: next };
}

export function reverseStops(stops: readonly GradientStop[]): GradientStop[] {
  return stops.toReversed().map((stop) => ({ ...stop, position: 100000 - stop.position }));
}

/** 透明度を含むCSSの色。 */
export function stopCss(color: Color, theme: Theme): string {
  const alpha = Math.round(((color.alpha ?? OPAQUE) / OPAQUE) * 255);
  return `#${resolveColor(color, theme)}${alpha.toString(16).padStart(2, "0")}`;
}

export function stopsCss(stops: readonly GradientStop[], theme: Theme): string {
  return `linear-gradient(90deg, ${stops.map((stop) => `${stopCss(stop.color, theme)} ${stop.position / 1000}%`).join(", ")})`;
}
