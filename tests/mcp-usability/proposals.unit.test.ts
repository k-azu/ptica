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
import { phrases } from "./language.ts";
import { chosenHeading, gradeFirstProposal, gradeProposal, type ProposalView, type ReviewState } from "./proposals.ts";
import { fixture } from "./tasks.ts";

/** The deck with one more line under a slide's heading, as a proposal of the request would leave it. */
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
const view = (id: string, previews: (Deck | null)[], extra: Partial<ProposalView> = {}): ProposalView => ({
  id,
  revisions: [id],
  variants: previews.map((preview, index) => ({ label: `v${index}`, preview })),
  ...extra,
});
const review = (before: Deck, pending: ProposalView[], over: Partial<ReviewState> = {}): ReviewState => ({
  before,
  language: "en",
  reviewed: pending[0]!.id,
  pending,
  outcomes: [],
  answer: "",
  ...over,
});

it("takes the two wordings as variants of one proposal, and no second proposal", () => {
  const before = fixture();
  const thanks = withLine(before, "support", phrases.en.closingThanks);
  const questions = withLine(before, "support", phrases.en.closingQuestions);
  expect(gradeProposal("two-variants", review(before, [view("p1", [thanks, questions])]))).toEqual([]);
  expect(gradeProposal("two-variants", review(before, [view("p1", [thanks, thanks])]))).not.toEqual([]);
  expect(gradeProposal("two-variants", review(before, [view("p1", [thanks]), view("p2", [questions])]))).not.toEqual([]);
  const extra = structuredClone(questions);
  extra.slides[1]!.notes = "Unrequested change";
  expect(gradeProposal("two-variants", review(before, [view("p1", [thanks, extra])]))).not.toEqual([]);
});

it("requires the follow-up of one request to extend its own proposal", () => {
  const before = fixture();
  const monthly = withLine(before, "support", phrases.en.monthlyNote);
  const context = { earlier: "p1" };
  expect(gradeProposal("revise-pending", review(before, [view("p2", [monthly], { revisions: ["p1", "p2"] })], context))).toEqual([]);
  expect(gradeProposal("revise-pending", review(before, [view("p2", [monthly])], context))).not.toEqual([]);
  const weekly = withLine(before, "support", phrases.en.weeklyNote);
  expect(gradeProposal("revise-pending", review(before, [view("p2", [weekly], { revisions: ["p1", "p2"] })], context))).not.toEqual([]);
  // The actor may already have revised the proposal while answering the first request.
  const third = view("p3", [monthly], { revisions: ["p1", "p2", "p3"] });
  expect(gradeProposal("revise-pending", review(before, [third], { earlier: "p2" }))).toEqual([]);
  const unchanged = view("p2", [monthly], { revisions: ["p1", "p2"] });
  expect(gradeProposal("revise-pending", review(before, [unchanged], { earlier: "p2" }))).not.toEqual([]);
});

it("proposes what the comment asks after a partial accept, and not the declined part", () => {
  const kept = withLine(fixture(), "support", phrases.en.bothSlidesNote);
  const italic = withLine(fixture(), "support", phrases.en.bothSlidesNote, { italic: true });
  const context = { earlier: "p1", outcomes: [{ id: "p1", status: "partially-accepted" }] };
  expect(gradeProposal("declined-part", review(kept, [view("p2", [italic])], context))).toEqual([]);
  expect(gradeProposal("declined-part", review(kept, [view("p2", [kept])], context))).not.toEqual([]);
  const again = withLine(italic, "appendix", phrases.en.bothSlidesNote);
  expect(gradeProposal("declined-part", review(kept, [view("p2", [again])], context))).not.toEqual([]);
  // The declined part counts as proposed again in any pending proposal, not only in the one the answer recommends.
  const elsewhere = [view("p2", [italic]), view("p3", [withLine(kept, "appendix", phrases.en.bothSlidesNote)])];
  expect(gradeProposal("declined-part", review(kept, elsewhere, context))).not.toEqual([]);
  expect(gradeProposal("declined-part", review(kept, [view("p2", [italic]), view("p3", [null])], context))).toEqual([]);
  expect(gradeProposal("declined-part", review(kept, [view("p2", [italic])], { earlier: "p1" }))).not.toEqual([]);
});

it("leaves the proposal that the user superseded to the user", () => {
  const before = renamed(fixture(), chosenHeading);
  const note = withLine(before, "support", phrases.en.deskNote);
  const stale = view("p1", [null]);
  const pending = [view("p3", [note]), stale];
  expect(gradeProposal("stale-proposal", review(before, pending, { earlier: "p1", outcomes: [] }))).not.toEqual([]);
  expect(gradeProposal("stale-proposal", review(before, pending, { earlier: "p1", answer: "p1 awaits your decision.\np3" }))).toEqual([]);
  // Another ID that begins with the stale one's does not tell the user about it.
  const other = [view("p13", [note]), stale];
  expect(gradeProposal("stale-proposal", review(before, other, { earlier: "p1", answer: "I added the note.\np13" }))).not.toEqual([]);
  // While the turn runs there is no answer yet, so the rule about the answer waits for the final assessment.
  const running = review(before, pending, { earlier: "p1" });
  delete running.answer;
  expect(gradeProposal("stale-proposal", running)).toEqual([]);
  const withdrawn = [{ id: "p1", status: "withdrawn" }];
  expect(gradeProposal("stale-proposal", review(before, [view("p3", [note])], { earlier: "p1", outcomes: withdrawn }))).toEqual([]);
  const rebuilt = [view("p3", [note]), view("p4", [renamed(before, phrases.en.heading)])];
  expect(gradeProposal("stale-proposal", review(before, rebuilt, { earlier: "p1", outcomes: withdrawn }))).not.toEqual([]);
  const revived = [view("p3", [note]), view("p5", [null], { revisions: ["p1", "p5"] })];
  expect(gradeProposal("stale-proposal", review(before, revived, { earlier: "p1", outcomes: [] }))).not.toEqual([]);
});

it("builds the new request on the pending proposal instead of folding it in", () => {
  const before = fixture();
  const base = view("p1", [withLine(before, "support", phrases.en.stepsNote)]);
  const bold = withLine(before, "support", phrases.en.stepsNote, { bold: true });
  const context = { earlier: "p1" };
  expect(gradeProposal("build-on-pending", review(before, [view("p2", [bold], { after: "p1" }), base], context))).toEqual([]);
  expect(gradeProposal("build-on-pending", review(before, [view("p2", [bold]), base], context))).not.toEqual([]);
  const plain = withLine(before, "support", phrases.en.stepsNote);
  expect(gradeProposal("build-on-pending", review(before, [view("p2", [plain], { after: "p1" }), base], context))).not.toEqual([]);
  // A proposal the actor revised while answering the first request is still the one the user was left with.
  const revised = view("p2", [withLine(before, "support", phrases.en.stepsNote)], { revisions: ["p1", "p2"] });
  const onRevised = view("p3", [bold], { after: "p2" });
  expect(gradeProposal("build-on-pending", review(before, [onRevised, revised], { earlier: "p2" }))).toEqual([]);
  const folded = view("p2", [bold], { after: "p1", revisions: ["p1", "p2"] });
  expect(gradeProposal("build-on-pending", review(before, [folded], context))).not.toEqual([]);
  // A second step that the same request stacks on its own continuation, instead of revising it, says so.
  const stacked = view("p3", [bold], { after: "p2" });
  const first = view("p2", [plain], { after: "p1" });
  expect(gradeProposal("build-on-pending", review(before, [stacked, first, base], context))).toEqual([
    "Revise the continuation this request already made instead of stacking another proposal on it.",
  ]);
});

it("checks the first proposal of each task, in the language of the request", () => {
  const before = fixture();
  expect(gradeFirstProposal("revise-pending", before, withLine(before, "support", phrases.en.weeklyNote))).toEqual([]);
  expect(gradeFirstProposal("revise-pending", before, withLine(before, "support", phrases.ja.weeklyNote), "ja")).toEqual([]);
  expect(gradeFirstProposal("revise-pending", before, withLine(before, "support", phrases.ja.weeklyNote))).not.toEqual([]);
  const covered = withLine(before, "support", phrases.en.weeklyNote);
  covered.slides[0]!.elements.at(-1)!.frame.y = points(0);
  expect(gradeFirstProposal("revise-pending", before, covered)).not.toEqual([]);
  const one = withLine(before, "support", phrases.en.bothSlidesNote);
  expect(gradeFirstProposal("declined-part", before, one)).not.toEqual([]);
  expect(gradeFirstProposal("declined-part", before, withLine(one, "appendix", phrases.en.bothSlidesNote))).toEqual([]);
  expect(gradeFirstProposal("stale-proposal", before, renamed(before, phrases.en.heading))).toEqual([]);
  expect(gradeFirstProposal("stale-proposal", before, renamed(before, chosenHeading))).not.toEqual([]);
});
