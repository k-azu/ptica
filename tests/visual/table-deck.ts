import {
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  inches,
  type Paragraph,
} from "@ptica/extension-office/model";
import { tableDeck } from "../../packages/ooxml/examples/table-deck.ts";
import type { KnownDifference } from "./known-differences.ts";
import { referenceFonts } from "./reference-fonts.ts";

export const deck = tableDeck();
deck.theme.fonts = referenceFonts;
export const images = {};

// Decks that were converted from Google Slides center the text of their cells in the line. Meiryo shows the difference best:
// its ascent and descent are 1.5 em together, so its baseline moves by 0.06 em, and by 0.2 em with a line spacing of 150%.
const run = (text: string, size: number) =>
  createTextRun(text, { size, fonts: { latin: { kind: "name", value: "Meiryo" }, eastAsian: { kind: "name", value: "Meiryo" } } });
const alignments: Paragraph["fontAlign"][] = [undefined, "middle", "top", "bottom"];
const contents: { spacing: number; runs: () => ReturnType<typeof run>[] }[] = [
  { spacing: 100000, runs: () => [run("種類", 1400)] },
  { spacing: 150000, runs: () => [run("経験者との連携", 1400)] },
  { spacing: 100000, runs: () => [run("小", 1000), run("大", 1600), run("small", 1000)] },
];
const table = createTable("font-align", createFrame(inches(0.6), inches(0.6), inches(12), inches(5.6)), alignments.length, contents.length);
for (const [index, cell] of table.cells.entries()) {
  const fontAlign = alignments[Math.floor(index / contents.length)];
  const { spacing, runs } = contents[index % contents.length]!;
  const inlines = runs();
  const paragraph = () =>
    createParagraph(structuredClone(inlines), {
      ...(fontAlign ? { fontAlign } : {}),
      lineSpacing: { kind: "percent", value: spacing },
      endStyle: inlines[0]!.style,
    });
  cell.text = createTextBody([paragraph(), paragraph()], { anchor: "middle" });
}
deck.slides.push(createSlide("table-font-align", [table]));

const tallLines =
  "PowerPoint puts text with a line spacing of 150% lower when it centers it in the cell, because less space counts below the last line.";
export const knownDifferences: KnownDifference[] = [
  { slideId: "table-font-align", elementId: "font-align.r0c1", kind: "offset", atMost: 1.8, reason: tallLines },
  { slideId: "table-font-align", elementId: "font-align.r3c1", kind: "offset", atMost: 3.5, reason: tallLines },
];
