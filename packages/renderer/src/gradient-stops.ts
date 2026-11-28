import { type Fill, resolveColor, type Theme } from "@ptica/core/engine";

type Stop = Extract<Fill, { kind: "gradient" }>["stops"][number];

/**
 * Officeの両端2色と、線形型の両端が同色の3色は、明るい成分を広くする1.875乗の補間を使う。
 * https://learn.microsoft.com/en-us/answers/questions/2248059/non-preset-a-tilerect-behaves-strange-in-case-of-g
 * 描画用の中間色だけを作り、保存する停止点・テーマ参照は変えない。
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
  // 直接PNGで確認したパス型の往復3色は光量を補間する。線形型の1.875乗とは異なる。
  const linearLight = kind === "path" && mirrored;
  const toLinear = (v: number) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
  const toSrgb = (v: number) => (v <= 0.0031308 ? 12.92 * v : 1.055 * v ** (1 / 2.4) - 0.055);
  const steps = linearLight ? 256 : 64;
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
          const ratio = to[i]! > channel ? 1 - (1 - t) ** 1.875 : t ** 1.875;
          return Math.round(
            linearLight
              ? 255 * toSrgb(toLinear(channel / 255) * (1 - t) + toLinear(to[i]! / 255) * t)
              : channel + (to[i]! - channel) * ratio,
          )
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
