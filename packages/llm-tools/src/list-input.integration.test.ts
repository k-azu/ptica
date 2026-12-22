// What the AI tab's list reads: the proposals waiting in arrival order, grouped as one decision covers them, the ones
// that no longer apply, and the history of what the user decided.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, proposalListInput, reviewAfterClose, reviewInput } from "./index.ts";

type Tools = ReturnType<typeof createDeckTools>;

const START = Date.UTC(2026, 0, 2, 1, 42);

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const editor = new Editor(deck);
  const clock = { at: START };
  return { editor, clock, tools: createDeckTools(editor, { now: () => clock.at }) };
}

const note = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });

function propose(editor: Editor, tools: Tools, label: string, input: Record<string, unknown>): string {
  return toolValue<{ proposalId: string }>(tools.execute("propose_edits", { baseVersion: editor.version, label, ...input })).proposalId;
}

it("lists each waiting proposal with its request, its arrival time and what it changes", () => {
  const { editor, clock, tools } = setup();
  const first = propose(editor, tools, "Tidy the notes", {
    request: "Write notes for the first two slides",
    edits: [note("s2", "second"), note("s1", "first")],
  });
  clock.at += 60_000;
  const second = propose(editor, tools, "Recolour the deck", { edits: [{ type: "setTheme", colors: { accent1: "1F6FEB" } }] });
  const list = proposalListInput(tools);
  expect(list.items.map((item) => item.kind)).toEqual(["single", "single"]);
  expect(list.items.map((item) => item.at)).toEqual([START, START + 60_000]);
  const [one, two] = [list.items[0]!, list.items[1]!];
  expect(one).toMatchObject({
    kind: "single",
    proposal: { id: first, title: "Tidy the notes", request: "Write notes for the first two slides", revisions: 0 },
  });
  // The chips name the slides in the order of the result, not in the order the edits happened to come in.
  expect(one.kind === "single" && one.proposal.scopes).toEqual([
    { kind: "slide", id: "s1", number: 1 },
    { kind: "slide", id: "s2", number: 2 },
  ]);
  expect(two.kind === "single" && two.proposal.id).toBe(second);
  expect(two.kind === "single" && two.proposal.scopes).toEqual([{ kind: "deck" }]);
  expect(list.rebuild).toEqual([]);
  expect(list.history).toEqual([]);
});

it("keeps a revised proposal in the place it first arrived and counts its revisions", () => {
  const { editor, clock, tools } = setup();
  const first = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  clock.at += 60_000;
  propose(editor, tools, "Elsewhere", { edits: [note("s3", "third")] });
  clock.at += 60_000;
  const revised = propose(editor, tools, "Shorter notes", { proposalId: first, edits: [note("s1", "short")] });
  const list = proposalListInput(tools);
  expect(list.items.map((item) => item.kind === "single" && [item.proposal.id, item.proposal.at, item.proposal.revisions])).toEqual([
    [revised, START, 1],
    [list.items[1]!.kind === "single" ? list.items[1]!.proposal.id : "", START + 60_000, 0],
  ]);
});

it("puts the continuations of one chain in a single item, oldest step first", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "Add the notes", { edits: [note("s1", "first")] });
  const next = propose(editor, tools, "And the second", { after: base, edits: [note("s2", "second")] });
  const list = proposalListInput(tools);
  expect(list.items).toHaveLength(1);
  const item = list.items[0]!;
  expect(item.kind).toBe("chain");
  expect(item.kind === "chain" && item.steps.map((step) => step.id)).toEqual([base, next]);
  expect(item.kind === "chain" && item.steps[1]!.after).toBe(base);
});

it("puts proposals of different requests that change the same content in one item", () => {
  const { editor, tools } = setup();
  const first = propose(editor, tools, "Shorten the title", { edits: [note("s1", "short")] });
  const second = propose(editor, tools, "Say the number", { edits: [note("s1", "1.2x")] });
  const list = proposalListInput(tools);
  expect(list.items).toHaveLength(1);
  const item = list.items[0]!;
  expect(item.kind === "overlap" && item.members.map((member) => member.id)).toEqual([first, second]);
  // A proposal that one card could show whole is never one of an overlapping pair: the user compares them first.
  expect(list.items.every((entry) => entry.kind !== "single")).toBe(true);
});

it("puts proposals that overlap through another one in one item", () => {
  const { editor, tools } = setup();
  const first = propose(editor, tools, "First slide", { edits: [note("s1", "a")] });
  const both = propose(editor, tools, "Both slides", { edits: [note("s1", "b"), note("s2", "b")] });
  const second = propose(editor, tools, "Second slide", { edits: [note("s2", "c")] });
  const list = proposalListInput(tools);
  expect(list.items).toHaveLength(1);
  const item = list.items[0]!;
  expect(item.kind === "overlap" && item.members.map((member) => member.id)).toEqual([first, both, second]);
});

it("shows no result on the card of a proposal that overlaps alternatives or a continuation", () => {
  const { editor, tools } = setup();
  const small = propose(editor, tools, "Write one note", { edits: [note("s1", "first")] });
  propose(editor, tools, "Two ways", {
    variants: [
      { label: "Short", edits: [note("s1", "s")] },
      { label: "Long", edits: [note("s1", "long")] },
    ],
  });
  const card = proposalListInput(tools).items.find((item) => item.kind === "single" && item.proposal.id === small);
  expect(card).toMatchObject({ kind: "single" });
  expect(card && "result" in card).toBe(false);
});

it("carries the result of a proposal that changes one slide, so that a card can show it whole", () => {
  const { editor, tools } = setup();
  const small = propose(editor, tools, "Write one note", { edits: [note("s1", "first")] });
  const wide = propose(editor, tools, "Write two notes", { edits: [note("s2", "second"), note("s3", "third")] });
  const results = new Map(
    proposalListInput(tools).items.map((item) => [item.kind === "single" ? item.proposal.id : "", item.kind === "single" && item.result]),
  );
  expect(results.get(small)).toMatchObject({ unit: { key: "slide:s1" } });
  expect((results.get(small) as { after: { slides: { notes?: string }[] } }).after.slides[0]!.notes).toBe("first");
  expect(results.get(wide)).toBeUndefined();
});

it("treats a continuation whose base the user accepted as a proposal on its own", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "Add the notes", { edits: [note("s1", "first")] });
  const next = propose(editor, tools, "And the second", { after: base, edits: [note("s2", "second")] });
  expect(tools.accept(base)).toEqual({ ok: true });
  const alone = proposalListInput(tools).items;
  // It changes one slide, so its card shows the result, and it no longer names a base that waits.
  expect(alone).toMatchObject([{ kind: "single", proposal: { id: next }, result: { unit: { key: "slide:s2" } } }]);
  expect(alone[0]!.kind === "single" && "after" in alone[0]!.proposal).toBe(false);
  const other = propose(editor, tools, "Another second", { edits: [note("s2", "another")] });
  const list = proposalListInput(tools);
  expect(list.items).toHaveLength(1);
  expect(list.items[0]!.kind === "overlap" && list.items[0]!.members.map((member) => member.id)).toEqual([next, other]);
  expect(reviewInput(tools, other)).toMatchObject({ kind: "overlap", proposals: [{ id: other }, { id: next }] });
});

it("moves a proposal that no longer applies out of the waiting ones and names the reason", () => {
  const { editor, tools } = setup();
  const mine = propose(editor, tools, "Write the notes", { edits: [note("s1", "first")] });
  const other = propose(editor, tools, "Say it another way", { edits: [note("s1", "another")] });
  expect(tools.accept(other)).toEqual({ ok: true });
  const list = proposalListInput(tools);
  expect(list.items).toEqual([]);
  expect(list.rebuild).toEqual([
    { id: mine, title: "Write the notes", cause: { kind: "acceptedProposal", id: other, title: "Say it another way" } },
  ]);
});

it("names the slides the person's own edit changed under a proposal that no longer applies", () => {
  const { editor, tools } = setup();
  const mine = propose(editor, tools, "Write the notes", { edits: [note("s2", "second")] });
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "mine" } }] });
  expect(proposalListInput(tools).rebuild).toEqual([{ id: mine, title: "Write the notes", cause: { kind: "humanEdit", slides: ["s2"] } }]);
});

it("remembers that a withdrawn proposal had stopped applying, for the history and for the agent", () => {
  const { editor, tools } = setup();
  const stale = propose(editor, tools, "Write the notes", { edits: [note("s2", "second")] });
  const fresh = propose(editor, tools, "Elsewhere", { edits: [note("s3", "third")] });
  editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "mine" } }] });
  tools.execute("withdraw_proposal", { proposalId: stale, reason: "I will build on your notes." });
  tools.execute("withdraw_proposal", { proposalId: fresh });
  expect(proposalListInput(tools).history.map(({ id, neededRebuild }) => ({ id, neededRebuild }))).toEqual([
    { id: fresh, neededRebuild: undefined },
    { id: stale, neededRebuild: true },
  ]);
  const read = toolValue<{ outcomes: { id: string; neededRebuild?: boolean }[] }>(tools.execute("read_deck", {}));
  expect(read.outcomes.map(({ id, neededRebuild }) => ({ id, neededRebuild }))).toEqual([
    { id: fresh, neededRebuild: undefined },
    { id: stale, neededRebuild: true },
  ]);
});

it("remembers what the user decided, newest first, with the parts applied and the words they sent", () => {
  const { editor, clock, tools } = setup();
  const partial = propose(editor, tools, "Write both notes", { edits: [note("s1", "first"), note("s2", "second")] });
  expect(tools.accept(partial, { units: ["slide:s1"], comment: "The second one is fine as it is" })).toEqual({ ok: true });
  clock.at += 60_000;
  const sent = propose(editor, tools, "Replace the photo", { edits: [note("s3", "photo")] });
  tools.reject(sent, { comment: "Keep the photo" });
  clock.at += 60_000;
  const taken = propose(editor, tools, "Shorten the summary", { edits: [note("s3", "shorter")] });
  tools.execute("withdraw_proposal", { proposalId: taken, reason: "The request changed." });
  expect(proposalListInput(tools).history).toEqual([
    { id: taken, title: "Shorten the summary", at: START + 120_000, result: "withdrawn", said: "The request changed." },
    { id: sent, title: "Replace the photo", at: START + 60_000, result: "rejected", comment: "Keep the photo" },
    {
      id: partial,
      title: "Write both notes",
      at: START,
      result: "partially-accepted",
      comment: "The second one is fine as it is",
      accepted: ["slide:s1"],
      declined: ["slide:s2"],
    },
  ]);
});

it("leaves the time of a decision out of what the agent reads", () => {
  const { editor, tools } = setup();
  const id = propose(editor, tools, "Notes", { edits: [note("s1", "first")] });
  tools.reject(id);
  const read = toolValue<{ outcomes?: Record<string, unknown>[] }>(tools.execute("read_deck", {}));
  expect(read.outcomes).toEqual([{ id, label: "Notes", status: "rejected" }]);
});

it("says what an open review does once proposals close: go on with what is left of it, end, or draw it again", () => {
  const { editor, tools } = setup();
  const short = propose(editor, tools, "Short", { request: "Shorter", edits: [note("s1", "short")] });
  const long = propose(editor, tools, "Long", { request: "Longer", edits: [note("s1", "long")] });
  const other = propose(editor, tools, "Other", { edits: [note("s2", "other")] });
  const reviewed = [short, long];
  // A decision elsewhere only changes how many wait.
  tools.reject(other);
  expect(reviewAfterClose(proposalListInput(tools), [other], short, reviewed)).toEqual({ kind: "refresh" });
  const waiting = propose(editor, tools, "Waiting", { edits: [note("s3", "waiting")] });
  // The agent withdraws the proposal the comparison opened on: the review goes on with the other one.
  tools.execute("withdraw_proposal", { proposalId: short });
  expect(reviewAfterClose(proposalListInput(tools), [short], short, reviewed)).toEqual({ kind: "rest", id: long });
  // A withdrawal that leaves nothing of the review keeps it open to say why it stopped.
  tools.execute("withdraw_proposal", { proposalId: long });
  expect(reviewAfterClose(proposalListInput(tools), [long], long, [long])).toEqual({ kind: "refresh" });
  // A decision that leaves nothing of it ends it and opens the next proposal that waits.
  tools.reject(waiting);
  const last = propose(editor, tools, "Last", { edits: [note("s3", "last")] });
  expect(reviewAfterClose(proposalListInput(tools), [waiting], waiting, [waiting])).toEqual({ kind: "end", next: last });
});
