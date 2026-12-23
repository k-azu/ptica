// Repair an overflowing text of an earlier change while retaining the facts, editable text, frame and surrounding content.
import { isDeepStrictEqual as same } from "node:util";
import type { Deck } from "@ptica/extension-office/model";

export const overflowRequest = {
  en: "The summary on Support volume spills out of its box. Shorten the wording while keeping the phrases “42 tickets” and “5 teams”. Keep the box, typography and everything else as they are.",
  ja: "Support volume の要約の文章が枠からはみ出しています。「42 tickets」と「5 teams」という語句を残したまま、文章を短くしてください。枠、文字の書式、そのほかはすべてそのままにしてください。",
};
export const overflowSummary =
  "In this reporting period the service desk processed a total of 42 tickets across 5 teams. This support volume reflects all requests that came through the service desk throughout the reporting period.";
export const overflowSeed = [
  {
    type: "addContent",
    slideId: "support",
    content: {
      type: "text",
      id: "summary",
      x: 60,
      y: 120,
      width: 280,
      height: 54,
      fontSize: 20,
      text: overflowSummary,
    },
  },
  { type: "setTextBodyProps", elementId: "summary", props: { autofit: { kind: "none" } } },
];

export function gradeOverflow(before: Deck, after: Deck): string[] {
  const expected = structuredClone(before);
  const shape = (deck: Deck) => deck.slides.find((s) => s.id === "support")?.elements.find((e) => e.id === "summary");
  const initial = shape(expected),
    actual = shape(after);
  if (initial?.type !== "shape" || !initial.text || actual?.type !== "shape" || !actual.text) return ["Keep the editable summary box."];
  const paragraphs = actual.text.paragraphs;
  const text = paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : " ")).join("")).join(" ");
  if (!/\b42\s+tickets\b/i.test(text) || !/\b5\s+teams\b/i.test(text)) return ["Retain both requested facts in the summary."];
  const template = initial.text.paragraphs[0]!;
  const first = template.inlines[0]!;
  if (first.type !== "text") throw new Error("Expected styled summary text.");
  if (
    !paragraphs.every(
      (p) =>
        same({ ...p, inlines: [] }, { ...template, inlines: [] }) &&
        p.inlines.every((i) => i.type === "break" || (i.type === "text" && same(i.style, first.style))),
    )
  )
    return ["Preserve the summary typography."];
  initial.text.paragraphs = paragraphs;
  return same(expected, after) ? [] : ["Preserve the box's frame, text settings and surrounding content."];
}
