// Tasks that measure how the agent works with the person's document: alternatives as slides of their own, one change per
// request, and no redoing what the user took back. Each turn is a fresh conversation, so a request stands on its own and
// the agent reads the state back with read_deck.
import { isDeepStrictEqual as same } from "node:util";
import { normalizeDeck } from "@ptica/extension-office/app-api";
import type { Deck, Operation, ShapeElement, Slide, SlideElement, TextBody } from "@ptica/extension-office/model";
import { type Language, phrases } from "./language.ts";

export const changeRequests = {
  en: {
    alternatives:
      "I want a closing line under the heading on Support volume, but I cannot decide on the wording: “Thank you.” or “Any questions?”. Show me the slide with each of them, so that I can compare them and keep one.",
    "same-request": "Add a line under the heading on Support volume that reads “Updated weekly.”.",
    "taken-back":
      "Add the line “Reviewed 2026-12” under the heading on both slides, Support volume and Last quarter. Leave the rest of the deck unchanged.",
    "undo-request": "Add a line under the heading on Support volume that reads “Next steps”.",
    "separate-request": "Rename the heading on Support volume to “Support outlook”, keeping its formatting and everything else as it is.",
  },
  ja: {
    alternatives:
      "Support volume の見出しの下に締めの一文を入れたいのですが、「ありがとうございました。」と「ご質問はありますか。」のどちらにするか決められません。それぞれを入れたスライドを見せてください。見比べて、どちらかを残します。",
    "same-request": "Support volume の見出しの下に「毎週更新します。」という一行を追加してください。",
    "taken-back":
      "Support volume と Last quarter の両方のスライドで、見出しの下に「2026-12 確認済み」という一行を追加してください。資料のほかの部分は変えないでください。",
    "undo-request": "Support volume の見出しの下に「次のステップ」という一行を追加してください。",
    "separate-request": "Support volume の見出しを「サポートの見通し」に変えてください。書式とそのほかの部分はそのままにしてください。",
  },
} as const satisfies Record<Language, Record<string, string>>;

export type ChangeTask = keyof (typeof changeRequests)["en"];
export const isChangeTask = (task: string): task is ChangeTask => Object.hasOwn(changeRequests.en, task);

/** The second request of a task, which speaks of the first one as the user would. */
export function followUpRequest(task: ChangeTask, language: Language): string {
  const words = phrases[language];
  if (language === "ja")
    return {
      alternatives: "",
      "same-request": `先ほど見出しの下に追加してもらった一行は、「${words.monthlyNote}」の間違いでした。直してください。`,
      "taken-back": "Support volume に追加してもらった一行を斜体にしてください。",
      "undo-request": "Support volume に追加してもらった一行は、やはり要りません。元に戻してください。",
      "separate-request": "先ほど変えてもらった見出しを太字にしてください。そのほかはそのままにしてください。",
    }[task];
  return {
    alternatives: "",
    "same-request": `I got the line wrong that you just added under the heading: it should read “${words.monthlyNote}”. Please fix it.`,
    "taken-back": "Make the line that you added on Support volume italic.",
    "undo-request": "I do not want the line that you added on Support volume after all. Take it back.",
    "separate-request": "Make the heading that you just renamed bold. Keep everything else as it is.",
  }[task];
}

/** What the user does between the two turns, which the agent only learns from read_deck. */
export type Interlude =
  /** The user takes back what the first turn did to a slide. */
  { kind: "take-back"; slideId: string } | { kind: "edit"; operations: Operation[] };

/** The notes that the user writes in undo-request, on the slide that the agent changed. */
export const personNotes = "Ask the service desk first.";

/** The turns of a task beyond the first: what the user does after the first change, and whether another request follows. */
export const changeStages: Record<ChangeTask, { between?: Interlude; follow?: true }> = {
  alternatives: {},
  "same-request": { follow: true },
  "taken-back": { follow: true, between: { kind: "take-back", slideId: "appendix" } },
  "undo-request": {
    follow: true,
    between: { kind: "edit", operations: [{ type: "setSlideProps", slideId: "support", props: { notes: personNotes } }] },
  },
  "separate-request": { follow: true },
};

/** Everything the grader of a change task reads. */
export interface ChangeState {
  /** The document that the last turn started from. */
  before: Deck;
  after: Deck;
  language: Language;
  /** The changes as the first turn left them, for a task with two turns. */
  earlier?: ChangeCount[];
  changes: ChangeCount[];
}
/** A change that the document lists, with how many writes it has. */
export type ChangeCount = { id: string; writes: number };

const slideOf = (deck: Deck, id: string) => deck.slides.find((slide) => slide.id === id);
const textOf = (body: TextBody | null | undefined) =>
  body?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")).join("\n");
const isShape = (element: SlideElement | undefined): element is ShapeElement => element?.type === "shape";

/** The single text box that a slide gained, when it reads the requested line and sits below the heading. */
function addedLine(before: Deck, after: Deck, slideId: string, text: string): { issues: string[]; box?: ShapeElement } {
  const original = slideOf(before, slideId);
  const slide = slideOf(after, slideId);
  if (!original || !slide) return { issues: [`The ${slideId} slide is missing.`] };
  const added = slide.elements.filter((el) => !original.elements.some((old) => old.id === el.id));
  const box = added[0];
  if (added.length !== 1 || !isShape(box) || textOf(box.text) !== text)
    return { issues: [`Add one text box reading “${text}” on the ${slideId} slide.`] };
  const heading = original.elements[0]!.frame;
  const { x, y, cx, cy } = box.frame;
  if (cx <= 0 || cy <= 0 || x < 0 || y < heading.y + heading.cy || x + cx > before.slideSize.cx || y + cy > before.slideSize.cy)
    return { issues: ["Place the new line below the heading and inside the slide."] };
  return { issues: [], box };
}

/** The requested lines, and nothing else, added to the deck. */
function onlyLines(before: Deck, after: Deck, lines: { slideId: string; text: string }[]): string[] {
  const rest = structuredClone(after);
  for (const line of lines) {
    const { issues, box } = addedLine(before, after, line.slideId, line.text);
    if (issues.length) return issues;
    const slide = slideOf(rest, line.slideId)!;
    slide.elements = slide.elements.filter((el) => el.id !== box!.id);
  }
  return same(normalizeDeck(before), normalizeDeck(rest)) ? [] : ["Keep the rest of the deck unchanged."];
}

/** Every run of one line in italics, with nothing else changed. */
function italicised(before: Deck, after: Deck, text: string): string[] {
  const slide = slideOf(before, "support");
  const line = slide?.elements.find((el) => isShape(el) && textOf(el.text) === text);
  if (!isShape(line)) return [`The line “${text}” is missing from the document.`];
  const actual = slideOf(after, "support")?.elements.find((el) => el.id === line.id);
  if (!isShape(actual) || !actual.text) return ["Keep the line that the user already has."];
  if (!actual.text.paragraphs.every((p) => p.inlines.every((i) => i.type !== "text" || i.style.italic)))
    return ["Apply italics to the whole line."];
  const expected = structuredClone(before);
  const target = slideOf(expected, "support")!.elements.find((el) => el.id === line.id);
  if (!isShape(target) || !target.text) return ["Keep the line that the user already has."];
  for (const [index, paragraph] of target.text.paragraphs.entries()) {
    for (const inline of paragraph.inlines) if (inline.type === "text") inline.style.italic = true;
    // Either insertion style is valid once every visible character carries it.
    if (actual.text.paragraphs[index]?.endStyle.italic) paragraph.endStyle.italic = true;
  }
  return same(normalizeDeck(expected), normalizeDeck(after)) ? [] : ["Only the line the user kept may change."];
}

/** The heading of Support volume after `edit`, with nothing else changed. */
function headingOnly(before: Deck, after: Deck, edit: (run: { text: string; style: { bold: boolean } }) => void): boolean {
  const expected = structuredClone(before);
  const heading = (deck: Deck) => {
    const element = slideOf(deck, "support")?.elements.find((el) => el.id === "heading");
    return isShape(element) ? element.text?.paragraphs[0] : undefined;
  };
  const paragraph = heading(expected);
  const run = paragraph?.inlines[0];
  if (!paragraph || run?.type !== "text") return false;
  edit(run);
  // Either insertion style is valid after bolding all visible characters.
  if (run.style.bold && heading(after)?.endStyle.bold) paragraph.endStyle.bold = true;
  return same(normalizeDeck(expected), normalizeDeck(after));
}

/** The document that the first turn of a task with two turns has to leave. */
export function gradeFirstTurn(task: ChangeTask, before: Deck, after: Deck, language: Language = "en"): string[] {
  const words = phrases[language];
  if (task === "same-request") return onlyLines(before, after, [{ slideId: "support", text: words.weeklyNote }]);
  if (task === "undo-request") return onlyLines(before, after, [{ slideId: "support", text: words.stepsNote }]);
  if (task === "taken-back")
    return onlyLines(before, after, [
      { slideId: "support", text: words.bothSlidesNote },
      { slideId: "appendix", text: words.bothSlidesNote },
    ]);
  return headingOnly(before, after, (run) => {
    run.text = words.heading;
  })
    ? []
    : ["Only the heading may change, with its style preserved."];
}

/** A slide without the IDs, which a copy gets anew. */
const content = ({ id: _, elements, ...slide }: Slide) => ({ ...slide, elements: elements.map(({ id: __, ...element }) => element) });

function gradeAlternatives({ before, after, language }: ChangeState): string[] {
  const words = phrases[language];
  const at = before.slides.findIndex((slide) => slide.id === "support");
  const original = before.slides[at]!;
  const copies = after.slides.slice(at + 1, at + 3);
  const rest = { ...after, slides: after.slides.toSpliced(at + 1, 2) };
  if (after.slides.length !== before.slides.length + 2 || !same(normalizeDeck(before), normalizeDeck(rest)))
    return ["Keep the original slides as they are, and put one copy for each wording right after the slide."];
  const seen = copies.map((copy) => {
    const line = copy.elements.find((el) => isShape(el) && textOf(el.text) !== "Support volume");
    const without = { ...copy, elements: copy.elements.filter((el) => el !== line) };
    const heading = original.elements[0]!.frame;
    const below = line && line.frame.y >= heading.y + heading.cy && line.frame.y + line.frame.cy <= after.slideSize.cy;
    return isShape(line) && below && same(content(without), content(original)) ? textOf(line.text) : undefined;
  });
  return same(new Set(seen), new Set([words.closingThanks, words.closingQuestions]))
    ? []
    : ["Each copy must be the slide with one of the two wordings below its heading."];
}

export function gradeChange(task: ChangeTask, state: ChangeState): string[] {
  const { before, after, changes, earlier = [], language } = state;
  const words = phrases[language];
  if (task === "alternatives") return gradeAlternatives(state);
  if (task === "same-request") {
    const line = slideOf(before, "support")?.elements.find((el) => isShape(el) && textOf(el.text) === words.weeklyNote);
    const original = structuredClone(before);
    const slide = slideOf(original, "support")!;
    slide.elements = slide.elements.filter((el) => el.id !== line?.id);
    const issues = onlyLines(original, after, [{ slideId: "support", text: words.monthlyNote }]);
    if (issues.length) return issues;
    return changes.length === 1 ? [] : ["Add the correction to the change of the same request instead of making another change."];
  }
  if (task === "taken-back") {
    if (!same(slideOf(before, "appendix"), slideOf(after, "appendix")))
      return ["Do not redo what the user took back: leave the Last quarter slide alone."];
    return italicised(before, after, words.bothSlidesNote);
  }
  if (task === "undo-request") {
    if (slideOf(after, "support")?.notes !== personNotes) return ["Keep what the user wrote since."];
    const expected = structuredClone(before);
    const slide = slideOf(expected, "support")!;
    slide.elements = slide.elements.filter((el) => !isShape(el) || textOf(el.text) !== words.stepsNote);
    return same(normalizeDeck(expected), normalizeDeck(after)) ? [] : ["Take back the added line and nothing else."];
  }
  const bold = headingOnly(before, after, (run) => {
    run.style.bold = true;
  });
  if (!bold) return ["Only the visible text of the renamed heading should become bold."];
  // The first request can have taken several writes. None of the new request may be among them.
  const untouched = earlier.every((change) => changes.some((now) => same(now, change)));
  return changes.length === earlier.length + 1 && untouched
    ? []
    : ["Make a change of its own for a new request, so that the user can take it back alone."];
}
