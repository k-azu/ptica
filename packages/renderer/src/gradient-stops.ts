import { type Fill, resolveColor, type Theme } from "@ptica/core/engine";

type Stop = Extract<Fill, { kind: "gradient" }>["stops"][number];

/** The sRGB level of a channel that rises from 0 to 255, by position. Read from a PNG of PowerPoint with a gradient 1200 px wide. */
const LEVELS = [
  [0, 0],
  [0.004, 10],
  [0.016, 21],
  [0.04, 32],
  [0.08, 48],
  [0.15, 72],
  [0.4, 156],
  [0.5, 186],
  [0.6, 212],
  [0.7, 230],
  [0.8, 244],
  [0.9, 251],
  [1, 255],
] as const;

const toLinear = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
const toSrgb = (v: number) => (v <= 0.0031308 ? 12.92 * v : 1.055 * v ** (1 / 2.4) - 0.055);

/** How much of the brighter level the light holds at a position on the way from the darker one. */
function brighterShare(position: number): number {
  const next = LEVELS.findIndex(([at], i) => i > 0 && position <= at);
  const [from, low] = LEVELS[next - 1]!;
  const [to, high] = LEVELS[next]!;
  return toLinear((low + ((high - low) * (position - from)) / (to - from)) / 255);
}

/**
 * PowerPoint mixes the light of two colors at the ends of a gradient, and of three colors whose ends are equal, along a curve.
 * A path gradient with equal ends mixes evenly. All other stops blend their sRGB values.
 * Only the drawing gets the colors in between. The stops and theme references in the document stay as they are.
 */
export function gradientStops(stops: Stop[], theme: Theme, kind: "linear" | "path" = "linear"): Stop[] {
  const sorted = stops.toSorted((a, b) => a.position - b.position);
  const first = sorted[0],
    last = sorted.at(-1);
  if (!first || !last || first.position !== 0 || last.position !== 100000) return sorted;
  const mirrored =
    sorted.length === 3 &&
    sorted[1]!.position > 0 &&
    sorted[1]!.position < 100000 &&
    resolveColor(first.color, theme) === resolveColor(last.color, theme) &&
    (first.color.alpha ?? 100000) === (last.color.alpha ?? 100000);
  if (sorted.length !== 2 && !mirrored) return sorted;
  const even = kind === "path" && mirrored;
  const steps = even ? 256 : 64;
  const result: Stop[] = [];
  for (let part = 0; part < sorted.length - 1; part++) {
    const a = sorted[part]!,
      b = sorted[part + 1]!;
    const channels = (stop: Stop) =>
      resolveColor(stop.color, theme)
        .match(/../g)!
        .map((hex) => parseInt(hex, 16));
    const from = channels(a),
      to = channels(b);
    // 光量補間は暗部の変化が急なので細かく分割し、SVGとCSSで同じ停止点を使う。
    for (let step = 0; step < steps; step++) {
      const t = step / steps;
      const value = from
        .map((channel, i) => {
          const dark = toLinear(Math.min(channel, to[i]!) / 255);
          const bright = toLinear(Math.max(channel, to[i]!) / 255);
          const way = channel < to[i]! ? t : 1 - t;
          return Math.round(255 * toSrgb(dark + (bright - dark) * (even ? way : brighterShare(way))))
            .toString(16)
            .padStart(2, "0");
        })
        .join("")
        .toUpperCase();
      const alpha = Math.round((a.color.alpha ?? 100000) * (1 - t) + (b.color.alpha ?? 100000) * t);
      result.push({
        position: a.position + (b.position - a.position) * t,
        color: { kind: "rgb", value, ...(alpha !== 100000 ? { alpha } : {}) },
      });
    }
  }
  result.push(last);
  return result;
}
