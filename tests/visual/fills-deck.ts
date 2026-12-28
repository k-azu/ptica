import { fillDeck } from "../../packages/ooxml/examples/fill-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const images = {};
export const deck = structuredClone(fillDeck());
deck.theme.fonts = referenceFonts;

const INVERSE = "PowerPoint inverts the color in linear RGB, which gives a much lighter color than inverting the sRGB values.";
const PATH_GRADIENT = "Between white and a dark color, a path gradient of PowerPoint is darker and greyer.";
const PATTERN = "The bitmap of this pattern differs from the one of PowerPoint in shape, spacing or thickness.";
const CELLS = "The cells have a path gradient and a pattern, which differ in the same way as in the shapes.";
const WHOLE_SLIDE = "The differences in the patterns and path gradients add up.";

const PATTERN_PIXELS = {
  pct20: 0.0599,
  pct80: 0.0513,
  pct90: 0.0223,
  horz: 0.3064,
  vert: 0.1136,
  ltHorz: 0.4261,
  dkHorz: 0.0142,
  dkVert: 0.0142,
  narHorz: 0.0135,
  narVert: 0.0135,
  dashHorz: 0.1082,
  dashVert: 0.063,
  cross: 0.2024,
  dnDiag: 0.0992,
  upDiag: 0.0994,
  ltDnDiag: 0.1043,
  wdUpDiag: 0.1043,
  dashDnDiag: 0.033,
  dashUpDiag: 0.035,
  diagCross: 0.1026,
  lgCheck: 0.2085,
  lgGrid: 0.1392,
  smConfetti: 0.0278,
  lgConfetti: 0.1197,
  diagBrick: 0.159,
  solidDmnd: 0.108,
  plaid: 0.1197,
  sphere: 0.1287,
  weave: 0.0735,
  shingle: 0.0782,
  wave: 0.0552,
};

export const knownDifferences: KnownDifference[] = [
  { slideId: "fills", elementId: "pattern-horz", kind: "drawing", atMost: 59, reason: PATTERN },
  { slideId: "fills", elementId: "pattern-vert", kind: "drawing", atMost: 59, reason: PATTERN },
  { slideId: "fills", elementId: "color-2", kind: "pixels", atMost: 0.9119, reason: INVERSE },
  { slideId: "fills", elementId: "path-0", kind: "pixels", atMost: 0.0161, reason: PATH_GRADIENT },
  { slideId: "fills", elementId: "path-1", kind: "pixels", atMost: 0.1143, reason: PATH_GRADIENT },
  { slideId: "fills", elementId: "path-2", kind: "pixels", atMost: 0.0609, reason: PATH_GRADIENT },
  { slideId: "fills", elementId: "table", kind: "pixels", atMost: 0.0313, reason: CELLS },
  { slideId: "fills", kind: "pixels", atMost: 0.0403, reason: WHOLE_SLIDE },
  ...Object.entries(PATTERN_PIXELS).map(
    ([preset, atMost]): KnownDifference => ({ slideId: "fills", elementId: `pattern-${preset}`, kind: "pixels", atMost, reason: PATTERN }),
  ),
];
