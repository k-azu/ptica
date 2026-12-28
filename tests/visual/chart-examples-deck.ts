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

export const knownDifferences: KnownDifference[] = [];
