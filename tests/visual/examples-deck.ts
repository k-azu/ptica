import {
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
} from "@ptica/extension-office/model";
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

// Shifted text and picture bullets, which are smaller than their nominal size and leave the height of the line alone.
const run = (text: string, baseline = 0) => createTextRun(text, { size: 1800, baseline });
const textBox = (id: string, column: number, row: number, paragraphs: ReturnType<typeof createParagraph>[]) =>
  createTextBox(id, createFrame(points(20 + column * 150), points(20 + row * 170), points(145), points(160)), createTextBody(paragraphs));
deck.slides.push(
  createSlide("shifted", [
    ...[-25000, 30000].map((baseline, i) =>
      textBox(
        `shift${baseline}`,
        i,
        0,
        [0, baseline, 0].map((shift) => createParagraph([run("Hx"), run("2字", shift), run("Oあ")])),
      ),
    ),
    textBox(
      "shift-only",
      2,
      0,
      [0, 1, 2].map(() => createParagraph([run("2字", -25000)])),
    ),
    ...[25000, 75000, 100000, 150000, 200000].map((size, i) =>
      textBox(
        `picture-${size}`,
        i,
        1,
        [0, 1].map(() =>
          createParagraph([run("項目")], {
            marginLeft: points(50),
            indent: -points(50),
            bullet: { kind: "image", assetId: "gradient", size },
          }),
        ),
      ),
    ),
  ]),
);

const SUBSCRIPT = "The comparison reads the subscript as a line of its own. The positions agree.";
const DASHED_BOX = "The dashes of the outline start at another point, and the characters are less than 1 px off.";
const ROTATED = "PowerPoint draws the degree sign with the full-width glyph of the Japanese font. Lines of rotated text are not compared.";
const LINE_PIXEL = "The line lies on the neighboring row of pixels and fills most of its own region.";
const SMARTART = "PowerPoint places the text inside the circle, and Ptica at the top left of the frame of the text.";

export const knownDifferences: KnownDifference[] = [
  { slideId: "sample-text", elementId: "body", kind: "unverified", atMost: 1, reason: SUBSCRIPT },
  { slideId: "sample-text", elementId: "box", kind: "pixels", atMost: 0.0118, reason: DASHED_BOX },
  { slideId: "sample-shapes", elementId: "rotated", kind: "drawing", atMost: 79, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "rotated", kind: "line-breaks", atMost: 1, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "rotated", kind: "unverified", atMost: 3, reason: ROTATED },
  { slideId: "sample-shapes", elementId: "line", kind: "pixels", atMost: 0.2429, reason: LINE_PIXEL },
  { slideId: "sample-shapes", kind: "unverified", atMost: 3, reason: ROTATED },
  { slideId: "smartart-s", elementId: "circle", kind: "drawing", atMost: 511, reason: SMARTART },
  { slideId: "smartart-s", elementId: "text", kind: "offset", atMost: 56.4, reason: SMARTART },
];
