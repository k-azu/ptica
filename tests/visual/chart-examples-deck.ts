import { Editor, setHeaderFooter } from "@ptica/extension-office/app-api";
import { authoringDeck, authoringImages } from "../../packages/ooxml/examples/authoring-deck.ts";
import { bubbleDeck } from "../../packages/ooxml/examples/bubble-deck.ts";
import { chartDeck } from "../../packages/ooxml/examples/chart-deck.ts";
import { chartKindsDeck } from "../../packages/ooxml/examples/chart-kinds-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const images = authoringImages;

// An automatic date shows the day of the run in the language of the Office installation, so the comparison needs a fixed one.
const editor = new Editor(authoringDeck());
const { footer, date } = editor.deck.headerFooter!;
editor.transact({ operations: setHeaderFooter(editor.deck, { footer, date: { ...date, mode: "fixed" } }) });
export const deck = structuredClone(editor.deck);
deck.theme.fonts = referenceFonts;
deck.slides = Object.entries({ options: deck, kinds: chartKindsDeck(), combined: chartDeck(), bubble: bubbleDeck() }).flatMap(
  ([name, { slides }]) => structuredClone(slides).map((slide) => ({ ...slide, id: `${name}-${slide.id}` })),
);

const AXIS = "PowerPoint chooses another maximum or step for the value axis.";
const PLOT = "The plot of PowerPoint is a few pixels larger or smaller, and its labels are farther from the data.";
const PIE = "PowerPoint draws the pie or doughnut smaller and leaves more space around it.";
const LEGEND_KEYS = "The keys of the legend have another size, so its entries are a few pixels off.";
const LEGEND_ORDER = "PowerPoint lists the series of these horizontal bars in reverse order in the legend.";
const SIDE_LEGEND = "In a legend at the side, PowerPoint lists stacked series from top to bottom. Its plot is also a few pixels taller.";
const AREA_LABELS = "PowerPoint centers the first and the last label on the edge of the area, where half of the white text is invisible.";
const RADAR_LABELS = "PowerPoint places the data labels farther from the points and draws a larger plot.";

export const knownDifferences: KnownDifference[] = [
  { slideId: "options-chart-0", elementId: "c0", kind: "drawing", atMost: 10429, reason: PLOT },
  { slideId: "options-chart-0", elementId: "c0", kind: "pixels", atMost: 0.0178, reason: PLOT },
  { slideId: "options-chart-0", kind: "pixels", atMost: 0.0135, reason: PLOT },
  { slideId: "options-chart-1", elementId: "c1", kind: "drawing", atMost: 12755, reason: SIDE_LEGEND },
  { slideId: "options-chart-1", elementId: "c1", kind: "pixels", atMost: 0.0119, reason: SIDE_LEGEND },
  { slideId: "options-chart-2", elementId: "c2", kind: "drawing", atMost: 17913, reason: PLOT },
  { slideId: "options-chart-2", elementId: "c2", kind: "pixels", atMost: 0.0345, reason: PLOT },
  { slideId: "options-chart-2", kind: "pixels", atMost: 0.0262, reason: PLOT },
  { slideId: "options-chart-3", elementId: "c3", kind: "drawing", atMost: 13241, reason: PLOT },
  { slideId: "options-chart-4", elementId: "c4", kind: "drawing", atMost: 75, reason: AREA_LABELS },
  { slideId: "options-chart-5", elementId: "c5", kind: "drawing", atMost: 15940, reason: PIE },
  { slideId: "options-chart-5", elementId: "c5", kind: "pixels", atMost: 0.0287, reason: PIE },
  { slideId: "options-chart-5", kind: "pixels", atMost: 0.0219, reason: PIE },
  { slideId: "options-chart-6", elementId: "c6", kind: "drawing", atMost: 27583, reason: PIE },
  { slideId: "options-chart-6", elementId: "c6", kind: "pixels", atMost: 0.1052, reason: PIE },
  { slideId: "options-chart-6", kind: "pixels", atMost: 0.08, reason: PIE },
  { slideId: "options-chart-7", elementId: "c7", kind: "chart-text", atMost: 6, reason: AXIS },
  { slideId: "options-chart-7", elementId: "c7", kind: "drawing", atMost: 16708, reason: AXIS },
  { slideId: "options-chart-8", elementId: "c8", kind: "drawing", atMost: 2708, reason: RADAR_LABELS },
  { slideId: "options-chart-9", elementId: "c9", kind: "drawing", atMost: 14428, reason: PLOT },
  { slideId: "options-chart-9", elementId: "c9", kind: "pixels", atMost: 0.0332, reason: PLOT },
  { slideId: "options-chart-9", kind: "pixels", atMost: 0.0253, reason: PLOT },
  { slideId: "kinds-s0", elementId: "chart-0", kind: "drawing", atMost: 469, reason: LEGEND_KEYS },
  { slideId: "kinds-s1", elementId: "chart-1", kind: "drawing", atMost: 304, reason: LEGEND_ORDER },
  { slideId: "kinds-s4", elementId: "chart-4", kind: "drawing", atMost: 11, reason: LEGEND_KEYS },
  { slideId: "kinds-s6", elementId: "chart-6", kind: "chart-text", atMost: 1, reason: AXIS },
  { slideId: "kinds-s6", elementId: "chart-6", kind: "drawing", atMost: 13693, reason: AXIS },
  { slideId: "kinds-s6", elementId: "chart-6", kind: "pixels", atMost: 0.0321, reason: AXIS },
  { slideId: "kinds-s6", kind: "pixels", atMost: 0.0176, reason: AXIS },
  { slideId: "kinds-s8", elementId: "chart-8", kind: "chart-text", atMost: 6, reason: AXIS },
  { slideId: "kinds-s8", elementId: "chart-8", kind: "drawing", atMost: 11417, reason: AXIS },
  { slideId: "kinds-s8", elementId: "chart-8", kind: "pixels", atMost: 0.0146, reason: AXIS },
  { slideId: "kinds-s9", elementId: "chart-9", kind: "chart-text", atMost: 6, reason: AXIS },
  { slideId: "kinds-s9", elementId: "chart-9", kind: "drawing", atMost: 7177, reason: AXIS },
  { slideId: "kinds-s10", elementId: "chart-10", kind: "chart-text", atMost: 6, reason: AXIS },
  { slideId: "kinds-s10", elementId: "chart-10", kind: "drawing", atMost: 16724, reason: AXIS },
  { slideId: "kinds-s10", elementId: "chart-10", kind: "pixels", atMost: 0.0343, reason: AXIS },
  { slideId: "kinds-s10", kind: "pixels", atMost: 0.0187, reason: AXIS },
  { slideId: "kinds-s11", elementId: "chart-11", kind: "chart-text", atMost: 6, reason: AXIS },
  { slideId: "kinds-s11", elementId: "chart-11", kind: "drawing", atMost: 6419, reason: AXIS },
  { slideId: "kinds-s12", elementId: "chart-12", kind: "chart-text", atMost: 5, reason: AXIS },
  { slideId: "kinds-s12", elementId: "chart-12", kind: "drawing", atMost: 7977, reason: AXIS },
];
