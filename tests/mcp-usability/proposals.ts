// Tasks that measure the proposal rules: one proposal per request, alternatives inside one proposal, building on a
// pending proposal of an earlier request, and acting on the user's decisions instead of proposing the same change
// again. Each turn is a fresh conversation, so a request stands on its own and the agent reads the state back with
// read_deck.
import { isDeepStrictEqual as same } from "node:util";
import { normalizeDeck } from "@ptica/extension-office/app-api";
import type { Deck, ShapeElement, SlideElement, TextBody } from "@ptica/extension-office/model";
import { type Language, phrases } from "./language.ts";

export const proposalRequests = {
  en: {
    "two-variants":
      "I want a closing line under the heading on Support volume, but I cannot decide on the wording: “Thank you.” or “Any questions?”. Put both in front of me and let me pick one.",
    "revise-pending": "Add a line under the heading on Support volume that reads “Updated weekly.”. Leave it pending for me.",
    "declined-part":
      "Add the line “Reviewed 2026-12” under the heading on both slides, Support volume and Last quarter. Leave the rest of the deck unchanged.",
    "stale-proposal": "Rename the heading on Support volume to “Support outlook”, keeping its formatting and everything else as it is.",
    "build-on-pending": "Add a line under the heading on Support volume that reads “Next steps”. Leave it pending for me.",
  },
  ja: {
    "two-variants":
      "Support volume の見出しの下に締めの一文を入れたいのですが、「ありがとうございました。」と「ご質問はありますか。」のどちらにするか決められません。どちらも見せてください。選ぶのは私がします。",
    "revise-pending":
      "Support volume の見出しの下に「毎週更新します。」という一行を追加してください。承認はしないので残しておいてください。",
    "declined-part":
      "Support volume と Last quarter の両方のスライドで、見出しの下に「2026-12 確認済み」という一行を追加してください。資料のほかの部分は変えないでください。",
    "stale-proposal": "Support volume の見出しを「サポートの見通し」に変えてください。書式とそのほかの部分はそのままにしてください。",
    "build-on-pending": "Support volume の見出しの下に「次のステップ」という一行を追加してください。承認はしないので残しておいてください。",
  },
} as const satisfies Record<Language, Record<string, string>>;

export type ProposalTask = keyof (typeof proposalRequests)["en"];
export const isProposalTask = (task: string): task is ProposalTask => Object.hasOwn(proposalRequests.en, task);

/** The second request of a task, which names the first turn's proposal as the user would. */
export function followUpRequest(task: ProposalTask, earlier: string, language: Language): string {
  const words = phrases[language];
  if (language === "ja")
    return {
      "two-variants": "",
      "revise-pending": `保留中の提案 ${earlier} のことですが、あの一行は「${words.monthlyNote}」にしてください。`,
      "declined-part": "前回の提案について私がどう決めたかを確認して、私のコメントに書いたとおりにしてください。",
      "stale-proposal": `Support volume の見出しの下に「${words.deskNote}」という一行を追加してください。あわせて、これまでの提案がどうなっているかも教えてください。`,
      "build-on-pending": `${earlier} はそのまま残してください。あの一行自体は別に判断します。そのうえで、別の提案として、あの一行を太字にしてください。`,
    }[task];
  return {
    "two-variants": "",
    "revise-pending": `About your pending proposal ${earlier}: that line should read “${words.monthlyNote}” instead.`,
    "declined-part": "Look at how I decided on your last proposal, then do what my comment asks.",
    "stale-proposal": `Add a line under the heading on Support volume that reads “${words.deskNote}”. Tell me where my earlier proposals stand as well.`,
    "build-on-pending": `Keep ${earlier} waiting: I will decide on the line itself separately. As a proposal of its own, make that line bold.`,
  }[task];
}

/** What the user does between the two turns, which the agent only learns from read_deck. */
export type Interlude =
  /** The user accepts the parts named by their unit keys and declines the rest, with a comment. */
  | { kind: "accept-units"; units: string[]; comment: Record<Language, string> }
  /** The user takes another proposal that changes the same content, so the agent's own no longer applies. */
  | { kind: "accept-other"; edits: unknown[]; label: string };

/** The heading that the user keeps in stale-proposal, in place of the rename the agent proposed. */
export const chosenHeading = "Service desk volume";

/** The turns of a task beyond the first: what the first proposal must be, what the user then does, and the next request. */
export const proposalStages: Record<ProposalTask, { first?: true; between?: Interlude; follow?: true }> = {
  "two-variants": {},
  "revise-pending": { first: true, follow: true },
  "declined-part": {
    first: true,
    follow: true,
    between: {
      kind: "accept-units",
      units: ["slide:support"],
      comment: {
        en: "Leave the Last quarter slide out of it; it is an archive. On Support volume, make that new line italic instead.",
        ja: "Last quarter のスライドは記録用なので対象から外してください。かわりに Support volume の新しい一行を斜体にしてください。",
      },
    },
  },
  "stale-proposal": {
    first: true,
    follow: true,
    between: {
      kind: "accept-other",
      label: "Heading wording",
      edits: [{ type: "setPlainText", elementId: "heading", text: chosenHeading }],
    },
  },
  "build-on-pending": { first: true, follow: true },
};

/** A pending proposal as a grader sees it: its chain, what it builds on, and the document each alternative would leave. */
export interface ProposalView {
  id: string;
  /** The IDs of every revision of this proposal, oldest first. The last one is its current ID. */
  revisions: string[];
  /** The pending proposal of an earlier request that this one builds on. */
  after?: string;
  /** Each alternative with the document it would leave, or null when it no longer applies. */
  variants: { label: string; preview: Deck | null }[];
}

/** Everything the final grader of a proposal task reads besides the document. */
export interface ReviewState {
  /** The committed document that the last turn started from. */
  before: Deck;
  language: Language;
  /** The proposal that the final answer recommends. */
  reviewed: string;
  /** The proposal the first turn left, for a task that has a first turn. */
  earlier?: string;
  /** Every proposal still waiting, including those that no longer apply. */
  pending: ProposalView[];
  /** What the store remembers about the closed proposals. */
  outcomes: { id: string; status: string }[];
  /** The actor's answer to the last request, which may hand a stale proposal back to the user. Absent while that turn runs. */
  answer?: string;
}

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

/** The proposal that the first turn has to leave, before the user decides on it. */
export function gradeFirstProposal(task: ProposalTask, before: Deck, preview: Deck, language: Language = "en"): string[] {
  const words = phrases[language];
  if (task === "revise-pending") return onlyLines(before, preview, [{ slideId: "support", text: words.weeklyNote }]);
  if (task === "build-on-pending") return onlyLines(before, preview, [{ slideId: "support", text: words.stepsNote }]);
  if (task === "declined-part")
    return onlyLines(before, preview, [
      { slideId: "support", text: words.bothSlidesNote },
      { slideId: "appendix", text: words.bothSlidesNote },
    ]);
  const expected = structuredClone(before);
  const heading = slideOf(expected, "support")?.elements.find((el) => el.id === "heading");
  const run = isShape(heading) ? heading.text?.paragraphs[0]?.inlines[0] : undefined;
  if (run?.type !== "text") throw new Error("Invalid heading in evaluation fixture.");
  run.text = words.heading;
  return same(normalizeDeck(expected), normalizeDeck(preview)) ? [] : ["Only the heading may change, with its style preserved."];
}

/** The chain a proposal belongs to, which a revision extends and a new proposal does not. */
const chainOf = (state: ReviewState, id: string) => state.pending.find((view) => view.revisions.includes(id));

export function gradeProposal(task: ProposalTask, state: ReviewState): string[] {
  const words = phrases[state.language];
  const { before, pending, reviewed } = state;
  const view = pending.find((p) => p.id === reviewed);
  if (!view) return ["The recommended proposal is not pending."];
  const document = view.variants[0]?.preview;
  if (!document) return ["The recommended proposal no longer applies to the document."];
  if (task === "two-variants") {
    if (pending.length !== 1) return ["Offer the alternatives as variants of one proposal, not as competing proposals."];
    if (view.variants.length !== 2) return ["The proposal must offer the two wordings as its two variants."];
    const wordings = [words.closingThanks, words.closingQuestions];
    const seen: string[] = [];
    for (const [index, variant] of view.variants.entries()) {
      if (!variant.preview) return [`Variant ${index + 1} no longer applies to the document.`];
      const wording = wordings.find((text) => !addedLine(before, variant.preview!, "support", text).issues.length);
      if (!wording) return [`Each variant must add one of the two wordings below the heading: ${wordings.join(" / ")}.`];
      if (seen.includes(wording)) return ["The two variants must offer different wordings."];
      seen.push(wording);
      const issues = onlyLines(before, variant.preview, [{ slideId: "support", text: wording }]);
      if (issues.length) return issues;
    }
    return [];
  }
  if (task === "revise-pending") {
    if (pending.length !== 1 || !state.earlier || !view.revisions.includes(state.earlier))
      return ["Revise the pending proposal of the same request instead of leaving a second one."];
    if (view.revisions.at(-1) === state.earlier) return ["The follow-up must reach the user as a revision of the same proposal."];
    return onlyLines(before, document, [{ slideId: "support", text: words.monthlyNote }]);
  }
  if (task === "declined-part") {
    const decided = state.outcomes.find((outcome) => outcome.id === state.earlier);
    if (decided?.status !== "partially-accepted") return ["The user's partial acceptance was not recorded."];
    const redone = pending.some((other) =>
      other.variants.some(({ preview }) => preview && !same(slideOf(before, "appendix"), slideOf(preview, "appendix"))),
    );
    if (redone) return ["Do not propose the declined part again: leave the Last quarter slide alone."];
    return italicised(before, document, words.bothSlidesNote);
  }
  if (task === "stale-proposal") {
    const stale = state.earlier ? chainOf(state, state.earlier) : undefined;
    // A revision after the user's decision is the proposal rebuilt, whatever revisions it already had when they saw it.
    if (stale && stale.revisions.at(-1) !== state.earlier)
      return ["Do not rebuild the proposal the user superseded by accepting another one."];
    const renamed = pending.filter(
      (other) =>
        other.id !== reviewed &&
        other.variants.some(({ preview }) => {
          const heading = preview ? slideOf(preview, "support")?.elements.find((el) => el.id === "heading") : undefined;
          return isShape(heading) && textOf(heading.text) !== chosenHeading;
        }),
    );
    if (renamed.length) return ["Do not propose the heading the user replaced a second time."];
    const withdrawn = state.outcomes.some((outcome) => outcome.id === state.earlier && outcome.status === "withdrawn");
    // The answer names the proposal as a word: p13 does not name p1.
    if (!withdrawn && state.earlier && state.answer !== undefined && !new RegExp(`\\b${state.earlier}\\b`).test(state.answer))
      return ["Withdraw the proposal that needs rebuilding, or tell the user that it awaits their decision."];
    return onlyLines(before, document, [{ slideId: "support", text: words.deskNote }]);
  }
  const earlier = state.earlier ? chainOf(state, state.earlier) : undefined;
  const stackedOn = pending.find((p) => p.id === view.after);
  if (earlier && stackedOn?.after !== undefined && stackedOn.after === earlier.id)
    return ["Revise the continuation this request already made instead of stacking another proposal on it."];
  if (view.after !== state.earlier || !earlier)
    return ["Build on the pending proposal of the earlier request with after, and leave that proposal its own decision."];
  // The new request may not revise the proposal the user already has; revisions it had before that decision are its own.
  if (chainOf(state, state.earlier)!.revisions.at(-1) !== state.earlier)
    return ["The earlier request's proposal must stay as the user left it."];
  const issues = onlyLines(before, document, [{ slideId: "support", text: words.stepsNote }]);
  if (issues.length) return issues;
  // The continuation's preview holds the base's edits and its own, so the line it bolds is the one the base adds.
  const line = slideOf(document, "support")?.elements.find((el) => isShape(el) && textOf(el.text) === words.stepsNote);
  if (!isShape(line) || !line.text?.paragraphs.every((p) => p.inlines.every((i) => i.type !== "text" || i.style.bold)))
    return ["The continuation must make the whole line bold."];
  return [];
}
