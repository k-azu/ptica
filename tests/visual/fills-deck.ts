import { fillDeck } from "../../packages/ooxml/examples/fill-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const images = {};
export const deck = structuredClone(fillDeck());
deck.theme.fonts = referenceFonts;

// PowerPoint starts a pattern at the corner of the slide, and Ptica at the corner of the shape. On a grid of 8 px both starts agree,
// so the comparison sees only the bitmaps.
const GRID = 8 * 9525;
for (const element of deck.slides[0]!.elements)
  if (element.type === "shape" && element.fill.kind === "pattern") {
    element.frame.x = Math.round(element.frame.x / GRID) * GRID;
    element.frame.y = Math.round(element.frame.y / GRID) * GRID;
  }

export const knownDifferences: KnownDifference[] = [];
