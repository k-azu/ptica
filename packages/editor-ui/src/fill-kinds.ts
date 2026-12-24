import { applyColorEdit, type Color, type Deck, type Fill, PATTERN_PRESETS, type PatternPreset } from "@ptica/core/engine";
import { cssFill } from "@ptica/renderer/engine";
import { choiceGrid } from "./choice-grid.ts";
import { colorEdit, type PaintKind } from "./color-field.ts";
import type { PropertyFields } from "./property-fields.ts";

const firstColor = (fill: Fill): Color =>
  fill.kind === "solid"
    ? fill.color
    : fill.kind === "gradient"
      ? fill.stops.toSorted((a, b) => a.position - b.position)[0]!.color
      : fill.kind === "pattern"
        ? fill.foreground
        : { kind: "theme", value: "accent1" };
export const CENTER_FOCUS = { left: 50000, top: 50000, right: 50000, bottom: 50000 };

/** Another kind of fill with the colors of this one. An image has to be chosen, so none is made here. */
export function convertFill(fill: Fill, kind: PaintKind): Fill {
  if (fill.kind === kind || kind === "image") return fill;
  if (kind === "none") return { kind };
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
const COLUMNS = 9;
const SAMPLE = 24;

/** The pattern and its two colors. Returns the edit that a change makes. The colors keep the opacity they have. */
export function patternFields(
  fields: PropertyFields,
  fill: Pattern,
  { theme }: Deck,
  run: (edit: (pattern: Pattern) => Pattern) => void,
): (event?: Event) => (pattern: Pattern) => Pattern {
  const doc = fields.parent.ownerDocument;
  const grid = choiceGrid(
    doc,
    "柄",
    COLUMNS,
    PATTERN_PRESETS.map((preset) => ({
      label: PATTERN_LABELS[preset],
      checked: preset === fill.preset,
      dress: (cell) => {
        cell.style.background = cssFill({ ...fill, preset }, theme, SAMPLE, SAMPLE, 0.75) ?? "";
      },
      choose: () => run((pattern) => ({ ...pattern, preset })),
    })),
  );
  grid.classList.add("pg-pattern-samples");
  fields.append(grid);
  const colors = [
    ["foreground", fields.color("patternForeground", "線の色", fill.foreground, theme)],
    ["background", fields.color("patternBackground", "地の色", fill.background, theme)],
  ] as const;
  return (event) => (pattern) => {
    const next = { ...pattern };
    for (const [key, input] of colors) {
      const edit = colorEdit(event, input);
      if (edit && edit.kind !== "none") next[key] = applyColorEdit(pattern[key], edit);
    }
    return next;
  };
}
