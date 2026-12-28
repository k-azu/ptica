import type { Color, ColorTransform, Theme } from "./schema.ts";

const clamp = (value: number) => Math.max(0, Math.min(1, value));
type Triple = [number, number, number];

const toLinear = (value: number) => (value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4);
const toSrgb = (value: number) => (value <= 0.0031308 ? 12.92 * value : 1.055 * value ** (1 / 2.4) - 0.055);
const hex = (rgb: readonly number[]) =>
  rgb
    .map((x) =>
      Math.round(clamp(x) * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
    .toUpperCase();

/** The sRGB value, such as "FF8800", of a color in linear RGB with each channel from 0 to 1. */
export function linearRgbHex(rgb: readonly number[]): string {
  return hex(rgb.map((x) => toSrgb(clamp(x))));
}

function toHsl([r, g, b]: Triple): Triple {
  const max = Math.max(r, g, b),
    min = Math.min(r, g, b),
    delta = max - min,
    l = (max + min) / 2;
  if (delta === 0) return [0, 0, l];
  const sector = max === r ? (g - b) / delta : max === g ? (b - r) / delta + 2 : (r - g) / delta + 4;
  return [((sector + 6) % 6) / 6, delta / (1 - Math.abs(2 * l - 1)), l];
}

function toRgb([h, s, l]: Triple): Triple {
  const c = (1 - Math.abs(2 * l - 1)) * s,
    sector = h * 6,
    x = c * (1 - Math.abs((sector % 2) - 1)),
    m = l - c / 2;
  const channels =
    sector < 1 ? [c, x, 0] : sector < 2 ? [x, c, 0] : sector < 3 ? [0, c, x] : sector < 4 ? [0, x, c] : sector < 5 ? [x, 0, c] : [c, 0, x];
  return channels.map((v) => v + m) as Triple;
}

/** 色はそのままに不透明度だけを変える。100%はalphaを持たない。 */
export function withColorAlpha(color: Color, alpha: number | undefined): Color {
  const next = { ...color };
  delete next.alpha;
  return alpha === undefined || alpha === 100000 ? next : { ...next, alpha };
}

/** 色の置換と不透明度の変更を区別する。指定していない方は対象ごとに保つ。 */
export type ColorEdit = { kind: "color"; color: Color } | { kind: "alpha"; alpha: number };

/** 対象の色へ部分変更を適用する。テーマ参照と色変換も保持する。 */
export function applyColorEdit(color: Color, edit: ColorEdit): Color {
  return edit.kind === "alpha" ? withColorAlpha(color, edit.alpha) : withColorAlpha(edit.color, color.alpha);
}

/** 値を持たない色変換。OOXMLでは属性のない要素として書く。 */
export const VALUELESS_COLOR_TRANSFORMS: ReadonlySet<ColorTransform["kind"]> = new Set(["comp", "inv", "gray", "gamma", "invGamma"]);

const CHANNEL = { red: 0, green: 1, blue: 2 } as const;

/** 色変換を指定順に適用する。alpha は色の濃淡とは独立して扱う。 */
export function transformRgb(value: string, transforms: readonly ColorTransform[] = []): string {
  let rgb = [0, 2, 4].map((i) => parseInt(value.slice(i, i + 2), 16) / 255) as Triple;
  let hsl: Triple | undefined;
  const leaveHsl = () => {
    if (hsl) rgb = toRgb(hsl);
    hsl = undefined;
  };
  for (const transform of transforms) {
    const name = transform.kind;
    const v = transform.value / 100000;
    if (name === "tint" || name === "shade") {
      leaveHsl();
      // tint/shadeは光量を混合する。sRGBの符号値を直接混ぜるとPowerPointより暗くなる。
      rgb = rgb.map((x) => toSrgb(clamp(name === "tint" ? toLinear(x) * v + 1 - v : toLinear(x) * v))) as Triple;
    } else if (name === "inv" || name === "gray" || name === "gamma" || name === "invGamma") {
      leaveHsl();
      if (name === "inv") rgb = rgb.map((x) => toSrgb(1 - toLinear(x))) as Triple;
      else if (name === "gray") {
        const y = 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2];
        rgb = [y, y, y];
      } else rgb = rgb.map((x) => clamp(name === "gamma" ? toSrgb(x) : toLinear(x))) as Triple;
    } else if (name.startsWith("red") || name.startsWith("green") || name.startsWith("blue")) {
      leaveHsl();
      // 成分の変換は線形RGB（scRGB）の値に対して行う。
      const channel = CHANNEL[name.replace(/(Mod|Off)$/, "") as keyof typeof CHANNEL];
      const linear = toLinear(rgb[channel]);
      rgb[channel] = toSrgb(clamp(name.endsWith("Mod") ? linear * v : name.endsWith("Off") ? linear + v : v));
    } else {
      // 白・黒・無彩色を経由しても、未変更の色相と彩度を失わない。
      hsl ??= toHsl(rgb);
      if (name === "comp") hsl[0] = (hsl[0] + 0.5) % 1;
      else if (name.startsWith("hue")) {
        // hue・hueOff は1/60000度、hueMod は倍率。
        const turn = transform.value / 60000 / 360;
        const h = name === "hue" ? turn : name === "hueOff" ? hsl[0] + turn : hsl[0] * v;
        hsl[0] = h - Math.floor(h);
      } else {
        const index = name.startsWith("lum") ? 2 : 1;
        hsl[index] = clamp(name.endsWith("Mod") ? hsl[index] * v : name.endsWith("Off") ? hsl[index] + v : v);
      }
    }
  }
  if (hsl) rgb = toRgb(hsl);
  return hex(rgb);
}

/** テーマ参照と濃淡を描画用の RGB に解決する。文書の参照自体は変更しない。 */
export function resolveColor(color: Color, theme: Theme): string {
  return transformRgb(color.kind === "rgb" ? color.value : theme.colors[color.value], color.transforms);
}
