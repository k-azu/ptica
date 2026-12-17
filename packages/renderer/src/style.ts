// 単位・色・フォントを CSS の値に変換する。
import type { Color, Fill, FontRef, ImageAsset, Theme } from "@ptica/core/app-api";
import { resolveColor } from "@ptica/core/app-api";
import { fontFamilyNames } from "@ptica/core/engine";
import { gradientDirection, gradientFillTile, hasGradientTile } from "./gradient-fill.ts";
import { gradientStops } from "./gradient-stops.ts";
import { imageFillTile } from "./image-fill.ts";
import { pathGradientTileSvg } from "./path-gradient.ts";
import { PATTERN_PIXEL_EMU, patternTileSvg } from "./pattern.ts";

/** 1pt あたりの EMU。 */
const EMU_PER_POINT = 12700;

/**
 * PowerPointの行間 100% を、文字サイズに対する倍率で近似した値。
 * 実際はフォントの ascent・descent に依存する。差分の計測（tests/visual）で見直す。
 */
export const LINE_HEIGHT_FACTOR = 1.2;

/** EMU を px に変換する関数を作る。scale は 1EMU あたりの px。 */
export interface Units {
  px(emu: number): number;
  /** 1/100 pt を px に変換する。 */
  centiPoint(cpt: number): number;
}

export function createUnits(scale: number): Units {
  return {
    px: (emu) => emu * scale,
    centiPoint: (cpt) => (cpt / 100) * EMU_PER_POINT * scale,
  };
}

export function cssColor(color: Color, theme: Theme): string {
  const hex = resolveColor(color, theme);
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  const a = color.alpha === undefined ? 1 : color.alpha / 100000;
  return a === 1 ? `rgb(${r} ${g} ${b})` : `rgb(${r} ${g} ${b} / ${a})`;
}

export { gradientDirection };

function escapeCssString(value: string): string {
  return value.replace(/[\\"\n\r\f]/gu, (ch) => (ch === "\\" || ch === '"' ? `\\${ch}` : `\\${ch.codePointAt(0)!.toString(16)} `));
}

/** Stretch the uncropped portion of an image across the fill area. */
function cssImageFill(fill: Extract<Fill, { kind: "image" }>, url: string | undefined, width: number, height: number): string {
  if (!url) return "repeating-linear-gradient(45deg, #ddd 0 8px, #eee 8px 16px)";
  const c = fill.crop;
  const usableW = 1 - (c.left + c.right) / 100000;
  const usableH = 1 - (c.top + c.bottom) / 100000;
  if (usableW <= 0 || usableH <= 0) return "transparent";
  const fullW = width / usableW,
    fullH = height / usableH;
  return `url("${escapeCssString(url)}") ${(-c.left / 100000) * fullW}px ${(-c.top / 100000) * fullH}px / ${fullW}px ${fullH}px no-repeat`;
}

/** patternPixel は柄の1画素の表示上の大きさ（px）。imageUrl は画像の塗りのアセットのURLを返す。 */
export function cssFill(
  fill: Fill,
  theme: Theme,
  width: number,
  height: number,
  patternPixel = 1,
  imageUrl?: (assetId: string) => string | undefined,
  imageAsset?: (assetId: string) => ImageAsset | undefined,
): string {
  if (fill.kind === "none") return "transparent";
  if (fill.kind === "image") {
    const url = imageUrl?.(fill.assetId);
    if (url && (fill.tile || fill.alpha !== undefined)) {
      const tile = imageFillTile(
        fill,
        url,
        imageAsset?.(fill.assetId) ?? { pixelWidth: 1, pixelHeight: 1 },
        width,
        height,
        (patternPixel * 9525) / PATTERN_PIXEL_EMU,
      );
      return `url("data:image/svg+xml,${encodeURIComponent(tile.svg)}") ${tile.x}px ${tile.y}px / ${tile.width}px ${tile.height}px repeat`;
    }
    return cssImageFill(fill, url, width, height);
  }
  if (fill.kind === "solid") return cssColor(fill.color, theme);
  if (fill.kind === "pattern") {
    // 柄の1画素はスライド上の一定の長さ（図形の大きさに比例しない）。
    const tile = patternTileSvg(fill.preset, cssColor(fill.foreground, theme), cssColor(fill.background, theme), patternPixel * 8);
    return `url("data:image/svg+xml,${encodeURIComponent(tile)}") 0 0 / ${patternPixel * 8}px ${patternPixel * 8}px repeat`;
  }
  if (hasGradientTile(fill)) {
    const tile = gradientFillTile(fill, theme, width, height, "gradient");
    return `url("data:image/svg+xml,${encodeURIComponent(tile.svg)}") ${tile.x}px ${tile.y}px / ${tile.width}px ${tile.height}px repeat`;
  }
  if (fill.path) {
    const tile = pathGradientTileSvg(fill, theme, width, height);
    if (tile !== undefined) return `url("data:image/svg+xml,${encodeURIComponent(tile)}") 0 0 / 100% 100% no-repeat`;
    if (fill.path.kind === "circle") {
      const circle = gradientFillTile(fill, theme, width, height, "circle-fill");
      return `url("data:image/svg+xml,${encodeURIComponent(circle.svg)}") 0 0 / 100% 100% no-repeat`;
    }
    const f = fill.path.focus;
    const stops = gradientStops(fill.stops, theme, "path").map((stop) => `${cssColor(stop.color, theme)} ${stop.position / 1000}%`);
    return `radial-gradient(circle farthest-corner at ${(f.left + 100000 - f.right) / 2000}% ${(f.top + 100000 - f.bottom) / 2000}%, ${stops.join(", ")})`;
  }
  const direction = gradientDirection(fill, width, height);
  const angle = (Math.atan2(direction.y, direction.x) * 180) / Math.PI + 90;
  const stops = gradientStops(fill.stops, theme).map((stop) => `${cssColor(stop.color, theme)} ${stop.position / 1000}%`);
  return `linear-gradient(${angle}deg, ${stops.join(", ")})`;
}

export function fontName(font: FontRef, script: "latin" | "eastAsian", theme: Theme): string {
  if (font.kind === "name") return font.value;
  return theme.fonts[font.value][script];
}

/**
 * CSS の font-family。指定されたファミリーを優先し、OS間の別名を代替候補にする。
 * PowerPointはどこにもない書体を Calibri で描く（テーマの書体ではない）。PowerPoint 2019 で Aptos のテーマを
 * Calibri で描いたことを参照PDFで確かめた。ブラウザの既定の代わりの書体より先に置く。
 */
export function cssFontFamily(name: string, fallbacks: readonly string[] = []): string {
  return `${[...new Set([name, ...fallbacks].flatMap(fontFamilyNames))]
    .map((family) => `"${escapeCssString(family)}"`)
    .join(", ")}, "Calibri", sans-serif`;
}

/**
 * PowerPointが東アジア言語用のフォントで描く文字かどうか。
 * かな・漢字・ハングル・全角形・CJKの記号と句読点を対象にした近似。
 * 「×」（U+00D7）は、日本語の文でPowerPointが和文の書体（全角）で描く（PowerPoint 2019の参照PDF、2026-11-05）。
 * 同じ種類の記号（÷ など）は未確認なので含めない。
 */
const EAST_ASIAN =
  /[\u00D7\u1100-\u11FF\u2E80-\u2FDF\u2FF0-\u9FFF\uA960-\uA97F\uAC00-\uD7FF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF\u{20000}-\u{2FFFF}\u{30000}-\u{323AF}]/u;

/** 文字列を、欧文の部分と東アジア言語の部分に分ける。 */
export function splitByScript(text: string): { text: string; script: "latin" | "eastAsian" }[] {
  const out: { text: string; script: "latin" | "eastAsian" }[] = [];
  for (const ch of text) {
    const script = EAST_ASIAN.test(ch) ? "eastAsian" : "latin";
    const last = out.at(-1);
    if (last?.script === script) last.text += ch;
    else out.push({ text: ch, script });
  }
  return out;
}

/**
 * 欧文をカーニングする最小の文字サイズ（1/100pt）。PPTX の出力（@ptica/ooxml の templates.ts）がマスターに
 * kern="1200" を書くので、PowerPoint はこれ以上の大きさの欧文だけをカーニングする。和文はカーニングしない。
 * どちらも PowerPoint の PDF との比較で確かめた。
 */
export const KERNING_MIN_SIZE = 1200;
