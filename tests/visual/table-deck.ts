import { tableDeck } from "../../packages/ooxml/examples/table-deck.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const deck = tableDeck();
deck.theme.fonts = referenceFonts;
export const images = {};
