import { applyColorEdit, type Color, type Deck, type Fill, PATTERN_PRESETS, type PatternPreset } from "@ptica/core/engine";
import { colorValue } from "./color-picker.ts";
import type { PropertyFields } from "./property-fields.ts";

/** 設定欄の「塗りの種類」。線形・円形などの違いは、グラデーションの形の欄で選ぶ。 */
export type FillKindChoice = "solid" | "gradient" | "pattern" | "image";
export const FILL_KIND_OPTIONS = [
  ["solid", "単色"],
  ["gradient", "グラデーション"],
  ["pattern", "柄"],
] as const;
/** 画像を選べるホストでだけ出す。 */
export const FILL_KIND_OPTIONS_WITH_IMAGE = [...FILL_KIND_OPTIONS, ["image", "画像"]] as const;

export function fillKindChoice(fill: Fill): FillKindChoice {
  if (fill.kind === "pattern") return "pattern";
  if (fill.kind === "gradient") return "gradient";
  if (fill.kind === "image") return "image";
  return "solid";
}

const firstColor = (fill: Fill): Color =>
  fill.kind === "solid"
    ? fill.color
    : fill.kind === "gradient"
      ? fill.stops.toSorted((a, b) => a.position - b.position)[0]!.color
      : fill.kind === "pattern"
        ? fill.foreground
        : { kind: "theme", value: "accent1" };
export const CENTER_FOCUS = { left: 50000, top: 50000, right: 50000, bottom: 50000 };

/** 種類を切り替えるとき、元の色をできるだけ引き継ぐ。 */
export function convertFill(fill: Fill, kind: FillKindChoice): Fill {
  // 画像は選ぶ操作が要るので、種類の切り替えだけでは作らない。
  if ((fillKindChoice(fill) === kind && fill.kind !== "none") || kind === "image") return fill;
  const color = firstColor(fill);
  if (kind === "solid") return { kind: "solid", color };
  if (kind === "pattern")
    return {
      kind: "pattern",
      preset: "pct50",
      foreground: color,
      background:
        fill.kind === "gradient" ? fill.stops.toSorted((a, b) => b.position - a.position)[0]!.color : { kind: "theme", value: "lt1" },
    };
  return {
    kind: "gradient",
    angle: 0,
    scaled: true,
    stops: [
      { position: 0, color },
      { position: 100000, color: fill.kind === "pattern" ? fill.background : ({ kind: "theme", value: "lt1" } as Color) },
    ],
  };
}

const PATTERN_LABELS: Record<PatternPreset, string> = {
  pct5: "5%",
  pct10: "10%",
  pct20: "20%",
  pct25: "25%",
  pct30: "30%",
  pct40: "40%",
  pct50: "50%",
  pct60: "60%",
  pct70: "70%",
  pct75: "75%",
  pct80: "80%",
  pct90: "90%",
  horz: "横線",
  vert: "縦線",
  ltHorz: "横線（細）",
  ltVert: "縦線（細）",
  dkHorz: "横線（太）",
  dkVert: "縦線（太）",
  narHorz: "横線（狭い間隔）",
  narVert: "縦線（狭い間隔）",
  dashHorz: "横破線",
  dashVert: "縦破線",
  cross: "十字",
  dnDiag: "右下がり斜線",
  upDiag: "右上がり斜線",
  ltDnDiag: "右下がり斜線（細）",
  ltUpDiag: "右上がり斜線（細）",
  dkDnDiag: "右下がり斜線（太）",
  dkUpDiag: "右上がり斜線（太）",
  wdDnDiag: "右下がり斜線（幅広）",
  wdUpDiag: "右上がり斜線（幅広）",
  dashDnDiag: "右下がり破線",
  dashUpDiag: "右上がり破線",
  diagCross: "斜め十字",
  smCheck: "市松（小）",
  lgCheck: "市松（大）",
  smGrid: "格子（小）",
  lgGrid: "格子（大）",
  dotGrid: "点線の格子",
  smConfetti: "紙吹雪（小）",
  lgConfetti: "紙吹雪（大）",
  horzBrick: "れんが",
  diagBrick: "斜めのれんが",
  solidDmnd: "ひし形",
  openDmnd: "ひし形の枠",
  dotDmnd: "点のひし形",
  plaid: "格子縞",
  sphere: "球",
  weave: "織り目",
  divot: "くぼみ",
  shingle: "うろこ",
  wave: "波",
  trellis: "トレリス",
  zigZag: "ジグザグ",
};

type Pattern = Extract<Fill, { kind: "pattern" }>;

/** Changes only what the person changed. The rest, such as the opacity of the colors, stays as each pattern has it. */
function patternEdit(fields: PropertyFields, fill: Pattern, deck: Deck): (pattern: Pattern) => Pattern {
  const color = (key: string, first: Color, own: Color) => {
    if (!fields.dirty.has(key)) return own;
    const input = fields.fields.get(key) as HTMLInputElement;
    return applyColorEdit(own, { kind: "color", color: colorValue(input, first, deck.theme) });
  };
  return (pattern) => ({
    kind: "pattern",
    preset: (fields.dirty.has("patternPreset") ? fields.value("patternPreset") : pattern.preset) as PatternPreset,
    foreground: color("patternForeground", fill.foreground, pattern.foreground),
    background: color("patternBackground", fill.background, pattern.background),
  });
}

/** The fields of a pattern. Returns the edit that their changes make. */
export function patternFields(
  fields: PropertyFields,
  fill: Pattern,
  deck: Deck,
  rgb: (color: Color) => string,
): () => (pattern: Pattern) => Pattern {
  fields.select(
    "patternPreset",
    "柄",
    PATTERN_PRESETS.map((name) => [name, PATTERN_LABELS[name]] as const),
    fill.preset,
  );
  fields.input("patternForeground", "前景の色", rgb(fill.foreground), "color");
  fields.input("patternBackground", "背景の色", rgb(fill.background), "color");
  return () => patternEdit(fields, fill, deck);
}
