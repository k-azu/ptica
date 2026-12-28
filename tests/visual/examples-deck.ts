import { bulletDeck } from "../../packages/ooxml/examples/bullet-deck.ts";
import { gradientDeck } from "../../packages/ooxml/examples/gradient-deck.ts";
import { images, deck as sample } from "../../packages/ooxml/examples/sample-deck.ts";
import { smartArtDeck } from "../../packages/ooxml/examples/smartart-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export { images };

// One deck for the small examples, so that PowerPoint starts once for all of them.
export const deck = structuredClone(sample);
deck.theme.fonts = referenceFonts;
deck.slides = Object.entries({ sample, bullets: bulletDeck(), smartart: smartArtDeck(), gradients: gradientDeck() }).flatMap(
  ([name, { slides }]) => structuredClone(slides).map((slide) => ({ ...slide, id: `${name}-${slide.id}` })),
);

const SUBSCRIPT = "Ptica does not shrink a subscript. It takes more room than in PowerPoint and moves the lines below it down.";
const DASHED_BOX = "The dashes of the outline start at another point, and the characters are less than 1 px off.";
const ROTATED = "PowerPoint draws the degree sign with the full-width glyph of the Japanese font. Lines of rotated text are not compared.";
const LINE_PIXEL = "The line lies on the neighboring row of pixels and fills most of its own region.";
const NUMBERING =
  "The export writes the start number only in the first paragraph of a list, so PowerPoint continues a list that starts at 3 with 1. PowerPoint also draws the picture bullet smaller.";
const SMARTART = "PowerPoint places the text inside the circle, and Ptica at the top left of the frame of the text.";
const SCALED_ANGLE =
  "At a scaled angle of 45 degrees, PowerPoint runs the middle color along the diagonal of the box, and Ptica nearly across it.";

export const knownDifferences: KnownDifference[] = [
  { slideId: "sample-text", elementId: "body", kind: "drawing", atMost: 2250, reason: SUBSCRIPT },
  { slideId: "sample-text", elementId: "body", kind: "line-breaks", atMost: 3, reason: SUBSCRIPT },
  { slideId: "sample-text", elementId: "body", kind: "pixels", atMost: 0.0294, reason: SUBSCRIPT },
  { slideId: "sample-text", elementId: "box", kind: "pixels", atMost: 0.0118, reason: DASHED_BOX },
  { slideId: "sample-text", kind: "pixels", atMost: 0.0111, reason: SUBSCRIPT },
  { slideId: "sample-shapes", elementId: "rotated", kind: "drawing", atMost: 79, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "rotated", kind: "line-breaks", atMost: 1, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "rotated", kind: "unverified", atMost: 3, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "line", kind: "pixels", atMost: 0.2429, reason: LINE_PIXEL },
  { slideId: "sample-shapes", kind: "unverified", atMost: 3, reason: ROTATED },
  { slideId: "bullets-s", elementId: "t", kind: "drawing", atMost: 104, reason: NUMBERING },
  { slideId: "bullets-s", elementId: "t", kind: "line-breaks", atMost: 2, reason: NUMBERING },
  { slideId: "smartart-s", elementId: "circle", kind: "drawing", atMost: 511, reason: SMARTART },
  { slideId: "smartart-s", elementId: "text", kind: "offset", atMost: 56.4, reason: SMARTART },
  { slideId: "gradients-gradients", elementId: "table", kind: "drawing", atMost: 965, reason: SCALED_ANGLE },
  { slideId: "gradients-gradients", elementId: "table", kind: "pixels", atMost: 0.0692, reason: SCALED_ANGLE },
  { slideId: "gradients-gradients", kind: "pixels", atMost: 0.0137, reason: SCALED_ANGLE },
];
