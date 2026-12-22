// What a review screen reads about a pending proposal: its text, the results to choose between, the parts that can be
// accepted on their own, and why it cannot be applied any more.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, reviewInput } from "./index.ts";

type Tools = ReturnType<typeof createDeckTools>;

/** A clock the test moves itself, so that the arrival times it checks do not depend on when it runs. */
function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const editor = new Editor(deck);
  const clock = { at: Date.UTC(2026, 0, 2, 1, 42) };
  return { editor, clock, tools: createDeckTools(editor, { now: () => clock.at }) };
}

const note = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });

function propose(editor: Editor, tools: Tools, label: string, input: Record<string, unknown>): string {
  return toolValue<{ proposalId: string }>(tools.execute("propose_edits", { baseVersion: editor.version, label, ...input })).proposalId;
}

it("describes a proposal with its request, its explanation and the parts the user can accept on their own", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Tidy the notes", {
    request: "Write speaker notes for the first two slides",
    summary: "I wrote one line for each.",
    edits: [note("s1", "first"), note("s2", "second")],
  });
  const input = reviewInput(tools, id)!;
  expect(input).toMatchObject({
    id,
    version: editor.version,
    title: "Tidy the notes",
    request: "Write speaker notes for the first two slides",
    summary: "I wrote one line for each.",
    kind: "single",
    partial: true,
    waiting: 0,
  });
  expect(input.revisions.map((revision) => revision.id)).toEqual([id]);
  expect(input.revisions[0]!.at).toBe(Date.UTC(2026, 0, 2, 1, 42));
  expect(input.proposals).toEqual([
    { id, label: "Tidy the notes", request: "Write speaker notes for the first two slides", revisions: input.revisions },
  ]);
  expect(input.blocked).toBeUndefined();
  expect(input.choices).toHaveLength(1);
  const [choice] = input.choices;
  expect(choice).toMatchObject({ proposalId: id, variant: 0, label: "" });
  expect(choice!.units.map((unit) => unit.key)).toEqual(["slide:s1", "slide:s2"]);
  expect(choice!.after.slides.map((slide) => slide.notes ?? "")).toEqual(["first", "second", ""]);
  expect(choice!.changes.slides).toEqual(["s1", "s2"]);
  // The document itself does not change while the user reviews it.
  expect(editor.deck.slides.map((slide) => slide.notes ?? "")).toEqual(["", "", ""]);
});

it("gives one choice per alternative, each with its own result and parts", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Two titles", {
    variants: [
      { label: "Short", edits: [note("s1", "short")] },
      { label: "Long", edits: [note("s1", "long"), note("s2", "and more")] },
    ],
  });
  const input = reviewInput(tools, id)!;
  expect(input.kind).toBe("variants");
  expect(input.partial).toBe(true);
  expect(input.choices.map((choice) => [choice.variant, choice.label])).toEqual([
    [0, "Short"],
    [1, "Long"],
  ]);
  expect(input.choices[0]!.units.map((unit) => unit.key)).toEqual(["slide:s1"]);
  expect(input.choices[1]!.units.map((unit) => unit.key)).toEqual(["slide:s1", "slide:s2"]);
  expect(input.choices[1]!.after.slides[1]!.notes).toBe("and more");
});

it("reviews a continuation together with the proposal it builds on, and refuses a partial accept", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "Add the notes", { edits: [note("s1", "first")] });
  const next = propose(editor, tools, "And the second", { after: base, edits: [note("s2", "second")] });
  const input = reviewInput(tools, next)!;
  expect(input.kind).toBe("chain");
  expect(input.partial).toBe(false);
  expect(input.proposals.map((proposal) => proposal.id)).toEqual([base, next]);
  // The continuation carries the result of both, so one preview shows what accepting applies.
  expect(input.choices[0]!.after.slides.map((slide) => slide.notes ?? "")).toEqual(["first", "second", ""]);
  // Each step carries the document it leaves, so that the review numbers each change with its step.
  expect(input.proposals.map((proposal) => proposal.after?.slides.map((slide) => slide.notes ?? ""))).toEqual([
    ["first", "", ""],
    ["first", "second", ""],
  ]);
  expect(input.waiting).toBe(0);
});

it("reviews two proposals that change the same slide side by side", () => {
  const { editor, tools } = setup();
  const first = propose(editor, tools, "Shorten the title", { request: "Make it shorter", edits: [note("s1", "short")] });
  const second = propose(editor, tools, "Say the number", { request: "Say the number", edits: [note("s1", "1.2x")] });
  const input = reviewInput(tools, first)!;
  expect(input.kind).toBe("overlap");
  expect(input.partial).toBe(false);
  expect(input.proposals.map((proposal) => proposal.id)).toEqual([first, second]);
  expect(input.choices.map((choice) => [choice.proposalId, choice.label, choice.request])).toEqual([
    [first, "Shorten the title", "Make it shorter"],
    [second, "Say the number", "Say the number"],
  ]);
  expect(input.choices[1]!.after.slides[0]!.notes).toBe("1.2x");
  // Each side carries its own revisions, so that the review can tell a revision of the other side too (R12).
  const revised = propose(editor, tools, "Say the number twice", { proposalId: second, edits: [note("s1", "1.2x, 1.2x")] });
  expect(reviewInput(tools, first)!.proposals[1]!.revisions.map((revision) => revision.id)).toEqual([second, revised]);
});

it("counts the proposals of other requests that wait for the review", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  propose(editor, tools, "Elsewhere", { edits: [note("s3", "third")] });
  expect(reviewInput(tools, id)!.waiting).toBe(1);
});

it("times each revision by the clock the host gave", () => {
  const { editor, clock, tools } = setup();
  const first = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  clock.at += 7 * 60_000;
  const revised = propose(editor, tools, "Shorter notes", { proposalId: first, edits: [note("s1", "short")] });
  expect(reviewInput(tools, revised)!.revisions).toEqual([
    { id: first, label: "Notes", at: Date.UTC(2026, 0, 2, 1, 42) },
    { id: revised, label: "Shorter notes", at: Date.UTC(2026, 0, 2, 1, 49) },
  ]);
});

it("keeps the review open and names what stopped the proposal, without the conflicts written for the agent", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  editor.transact({ origin: "user", operations: [{ type: "deleteSlide", slideId: "s1" }] });
  const input = reviewInput(tools, id)!;
  // The cause is all the screen needs: the conflicts of the rebase stay in proposalStatus, for the agent to read.
  expect(input.blocked).toEqual({ reason: "needs-rebuild", cause: { kind: "humanEdit" } });
  expect(input.choices).toEqual([]);
  expect(input.title).toBe("Notes");
});

it("names the accepted proposal that a pending one can no longer be applied over", () => {
  const { editor, tools } = setup();
  const mine = propose(editor, tools, "Write the notes", { edits: [note("s1", "first")] });
  const other = propose(editor, tools, "Say it another way", { edits: [note("s1", "another")] });
  expect(tools.accept(other)).toEqual({ ok: true });
  expect(reviewInput(tools, mine)!.blocked).toEqual({
    reason: "needs-rebuild",
    cause: { kind: "acceptedProposal", id: other, title: "Say it another way" },
  });
});

it("names the proposal a continuation builds on when that base is no longer under review", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "Add the notes", { edits: [note("s1", "first")] });
  const next = propose(editor, tools, "And the second", { after: base, edits: [note("s2", "second")] });
  // The base stops applying, so the continuation on top of it cannot be reviewed either.
  editor.transact({ origin: "user", operations: [{ type: "deleteSlide", slideId: "s1" }] });
  expect(reviewInput(tools, next)!.blocked).toEqual({
    reason: "needs-rebuild",
    cause: { kind: "base", id: base, title: "Add the notes", change: "needs-rebuild" },
  });
});

it("says that a continuation closed because the agent withdrew its base, not because the user decided", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "Add the notes", { edits: [note("s1", "first")] });
  const next = propose(editor, tools, "And the second", { after: base, edits: [note("s2", "second")] });
  toolValue(tools.execute("withdraw_proposal", { proposalId: base }));
  expect(reviewInput(tools, next)!.blocked).toEqual({ reason: "base-withdrawn", base, title: "Add the notes" });
});

it("compares every proposal that overlaps another one of its group, however many steps apart", () => {
  const { editor, tools } = setup();
  const first = propose(editor, tools, "First slide", { edits: [note("s1", "a")] });
  const both = propose(editor, tools, "Both slides", { edits: [note("s1", "b"), note("s2", "b")] });
  const second = propose(editor, tools, "Second slide", { edits: [note("s2", "c")] });
  for (const id of [first, second]) {
    const input = reviewInput(tools, id)!;
    expect(input.kind).toBe("overlap");
    expect(input.proposals.map((p) => p.id).sort()).toEqual([first, both, second].sort());
    expect(input.waiting).toBe(0);
  }
});

it("counts each item that will wait after the review once, and never a proposal that no longer applies", () => {
  const { editor, tools } = setup();
  const broken = propose(editor, tools, "Broken", { edits: [note("s1", "n")] });
  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }] });
  const id = propose(editor, tools, "Under review", { edits: [note("s1", "r")] });
  const base = propose(editor, tools, "Chain", { edits: [note("s2", "x")] });
  propose(editor, tools, "Chain, next", { after: base, edits: [note("s2", "y")] });
  propose(editor, tools, "One way", { edits: [note("s3", "p")] });
  propose(editor, tools, "Another way", { edits: [note("s3", "q")] });
  expect(tools.proposalStatus(broken).status).toBe("needs-rebuild");
  // The chain and the two that overlap wait as one item each.
  expect(reviewInput(tools, id)!.waiting).toBe(2);
  expect(reviewInput(tools, broken)!.waiting).toBe(3);
});

it("says that the agent withdrew the proposal, in the agent's own words", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  tools.execute("withdraw_proposal", { proposalId: id, reason: "The request changed." });
  const input = reviewInput(tools, id)!;
  expect(input.blocked).toEqual({ reason: "withdrawn", said: "The request changed." });
  expect(input.choices).toEqual([]);
});

it("knows nothing about an unknown proposal", () => {
  const { tools } = setup();
  expect(reviewInput(tools, "p99")).toBeUndefined();
});
