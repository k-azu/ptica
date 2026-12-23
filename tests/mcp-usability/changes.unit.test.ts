import {
  createFrame,
  createParagraph,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  points,
  type TextStyle,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { type ChangeCount, type ChangeState, gradeChange, gradeFirstTurn, personNotes } from "./changes.ts";
import { phrases } from "./language.ts";
import { fixture } from "./tasks.ts";

/** The deck with one more line under a slide's heading, as the request asks for it. */
function withLine(deck: Deck, slideId: string, text: string, style: Partial<TextStyle> = {}) {
  const copy = structuredClone(deck);
  copy.slides
    .find((slide) => slide.id === slideId)!
    .elements.push(
      createTextBox(
        `${slideId}-note`,
        createFrame(points(64), points(90), points(320), points(40)),
        createTextBody([createParagraph([createTextRun(text, style)])]),
      ),
    );
  return copy;
}
function renamed(deck: Deck, text: string) {
  const copy = structuredClone(deck);
  const heading = copy.slides[0]!.elements.find((el) => el.id === "heading");
  const run = heading?.type === "shape" ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
  if (run?.type !== "text") throw new Error("Invalid heading in evaluation fixture.");
  run.text = text;
  return copy;
}
function withBoldHeading(deck: Deck) {
  const copy = structuredClone(deck);
  const heading = copy.slides[0]!.elements[0]!;
  const run = heading.type === "shape" ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
  if (run?.type !== "text") throw new Error("Expected a heading.");
  run.style.bold = true;
  return copy;
}
const state = (before: Deck, after: Deck, over: Partial<ChangeState> = {}): ChangeState => ({
  before,
  after,
  language: "en",
  earlier: [{ id: "c1", writes: 1 }],
  changes: [{ id: "c1", writes: 2 }],
  ...over,
});
/** The deck with copies of the Support volume slide right after it, as duplicateSlide makes them, each with a line. */
function withCopies(deck: Deck, texts: string[]) {
  const copies = texts.map((_, i) => {
    const slide = structuredClone(deck.slides[0]!);
    return { ...slide, id: `copy-${i}`, elements: slide.elements.map((element) => ({ ...element, id: `copy-${i}-${element.id}` })) };
  });
  const result = { ...structuredClone(deck), slides: [deck.slides[0]!, ...copies, ...deck.slides.slice(1)] };
  return texts.reduce((next, text, i) => withLine(next, `copy-${i}`, text), result);
}

it("takes one copy for each wording right after the slide, which stays as it is", () => {
  const before = fixture();
  const wordings = [phrases.en.closingThanks, phrases.en.closingQuestions];
  const issues = (after: Deck) => gradeChange("alternatives", state(before, after));
  expect(issues(withCopies(before, wordings))).toEqual([]);
  expect(issues(withCopies(before, wordings.toReversed()))).toEqual([]);
  expect(issues(withCopies(before, [wordings[0]!, wordings[0]!]))).not.toEqual([]);
  expect(issues(withCopies(before, wordings.slice(0, 1)))).not.toEqual([]);
  expect(issues(withLine(withCopies(before, wordings.slice(1)), "support", wordings[0]!))).not.toEqual([]);
  const last = withCopies(before, wordings);
  last.slides = [last.slides[0]!, last.slides[3]!, last.slides[1]!, last.slides[2]!];
  expect(issues(last)).not.toEqual([]);
});

it("requires a change of its own for a correction, so that undo takes back the correction alone", () => {
  const before = withLine(fixture(), "support", phrases.en.weeklyNote);
  const monthly = withLine(fixture(), "support", phrases.en.monthlyNote);
  const first = { id: "c1", writes: 1 };
  const own = { earlier: [first], changes: [{ id: "c2", writes: 1 }, first] };
  expect(gradeChange("correction", state(before, monthly, own))).toEqual([]);
  expect(gradeChange("correction", state(before, before, own))).not.toEqual([]);
  expect(gradeChange("correction", state(before, monthly, { earlier: [first], changes: [{ id: "c1", writes: 2 }] }))).not.toEqual([]);
});

it("does what the user asks next, and not again what they took back", () => {
  const kept = withLine(fixture(), "support", phrases.en.bothSlidesNote);
  const italic = withLine(fixture(), "support", phrases.en.bothSlidesNote, { italic: true });
  expect(gradeChange("taken-back", state(kept, italic))).toEqual([]);
  expect(gradeChange("taken-back", state(kept, kept))).not.toEqual([]);
  expect(gradeChange("taken-back", state(kept, withLine(italic, "appendix", phrases.en.bothSlidesNote)))).not.toEqual([]);
});

it("takes the line back and keeps what the user wrote since", () => {
  const written = fixture();
  written.slides[0]!.notes = personNotes;
  const before = withLine(written, "support", phrases.en.stepsNote);
  expect(gradeChange("undo-request", state(before, written))).toEqual([]);
  expect(gradeChange("undo-request", state(before, before))).not.toEqual([]);
  expect(gradeChange("undo-request", state(before, fixture()))).not.toEqual([]);
});

it("makes a change of its own for a new request", () => {
  const before = renamed(fixture(), phrases.en.heading);
  const bold = withBoldHeading(before);
  const separate = [
    { id: "c1", writes: 1 },
    { id: "c2", writes: 1 },
  ];
  expect(gradeChange("separate-request", state(before, bold, { changes: separate }))).toEqual([]);
  expect(gradeChange("separate-request", state(before, bold))).not.toEqual([]);
  expect(gradeChange("separate-request", state(before, before, { changes: separate }))).not.toEqual([]);
});

it("lets the first request of two take several writes, as when the actor corrects itself", () => {
  const before = renamed(fixture(), phrases.en.heading);
  const bold = withBoldHeading(before);
  const first = { id: "c1", writes: 2 };
  const issues = (changes: ChangeCount[]) => gradeChange("separate-request", state(before, bold, { earlier: [first], changes }));
  expect(issues([first, { id: "c2", writes: 1 }])).toEqual([]);
  // The new request went into the change of the first one, alone or as well.
  expect(issues([{ id: "c1", writes: 3 }])).not.toEqual([]);
  expect(
    issues([
      { id: "c2", writes: 1 },
      { id: "c1", writes: 3 },
    ]),
  ).not.toEqual([]);
});

it("checks the first turn of each task, in the language of the request", () => {
  const before = fixture();
  expect(gradeFirstTurn("correction", before, withLine(before, "support", phrases.en.weeklyNote))).toEqual([]);
  expect(gradeFirstTurn("correction", before, withLine(before, "support", phrases.ja.weeklyNote), "ja")).toEqual([]);
  expect(gradeFirstTurn("correction", before, withLine(before, "support", phrases.ja.weeklyNote))).not.toEqual([]);
  const covered = withLine(before, "support", phrases.en.weeklyNote);
  covered.slides[0]!.elements.at(-1)!.frame.y = points(0);
  expect(gradeFirstTurn("correction", before, covered)).not.toEqual([]);
  const one = withLine(before, "support", phrases.en.bothSlidesNote);
  expect(gradeFirstTurn("taken-back", before, one)).not.toEqual([]);
  expect(gradeFirstTurn("taken-back", before, withLine(one, "appendix", phrases.en.bothSlidesNote))).toEqual([]);
  expect(gradeFirstTurn("separate-request", before, renamed(before, phrases.en.heading))).toEqual([]);
  expect(gradeFirstTurn("separate-request", before, renamed(before, "Service desk volume"))).not.toEqual([]);
});
