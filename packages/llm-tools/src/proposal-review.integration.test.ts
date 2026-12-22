// Reviewing proposals: accepting part of one, choosing between alternatives, building on a pending proposal, telling
// the agent why a proposal no longer applies, and what the agent reads back about decisions.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { type ClosedProposalStatus, createDeckTools, createHostDeckTools } from "./index.ts";

type Tools = ReturnType<typeof createDeckTools>;

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const editor = new Editor(deck);
  const closed: { id: string; status: ClosedProposalStatus }[] = [];
  const tools = createDeckTools(editor, { onProposalClosed: (id, status) => closed.push({ id, status }) });
  return { editor, tools, closed };
}

/** Speaker notes make a change that belongs to one slide and that a test can read back as a string. */
const note = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const notes = (editor: Editor) => editor.deck.slides.map((slide) => slide.notes ?? "");

function propose(editor: Editor, tools: Tools, label: string, input: Record<string, unknown>) {
  return toolValue<{ proposalId: string; variants?: { label: string }[] }>(
    tools.execute("propose_edits", { baseVersion: editor.version, label, ...input }),
  );
}
const proposeNotes = (editor: Editor, tools: Tools, label: string, edits: unknown[], extra: Record<string, unknown> = {}) =>
  propose(editor, tools, label, { edits, ...extra }).proposalId;

const overview = (tools: Tools) =>
  toolValue<{
    proposals?: {
      id: string;
      label: string;
      status: string;
      request?: string;
      summary?: string;
      variants?: string[];
      after?: string;
      overlapsWith?: string[];
      cause?: Record<string, unknown>;
    }[];
    outcomes?: ({ id: string; label: string; status: string } & Record<string, unknown>)[];
  }>(tools.execute("read_deck", {}));

it("applies only the part of a proposal the user chose and records both lists with their comment", () => {
  const { editor, tools, closed } = setup();
  const id = proposeNotes(editor, tools, "Notes for two slides", [note("s1", "first"), note("s2", "second")]);
  expect(tools.proposalUnits(id).map((unit) => unit.key)).toEqual(["slide:s1", "slide:s2"]);
  expect(tools.accept(id, { units: ["slide:s1"], comment: "Slide 2 reads well already." })).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["first", "", ""]);
  const status = {
    status: "partially-accepted",
    version: editor.version,
    acceptedUnits: ["slide:s1"],
    declinedUnits: ["slide:s2"],
    comment: "Slide 2 reads well already.",
  };
  expect(tools.proposalStatus(id)).toEqual(status);
  expect(closed).toEqual([{ id, status }]);
  // The proposal reads back as the document of its accept, and a later call names what the user kept.
  expect(toolValue(tools.execute("read_deck", { proposalId: id }))).toMatchObject({ proposalId: id, status: "accepted" });
  expect(tools.proposalError(id).body.code).toBe("proposal-partially-accepted");
});

it("keeps a new slide and its notes in one part, and refuses a selection that names no part of the proposal", () => {
  const { editor, tools } = setup();
  // The notes of the new slide cannot be applied without the slide, so both edits share a part.
  const id = proposeNotes(editor, tools, "A slide and its notes", [
    { type: "insertSlide", index: 3, slide: createSlide("n1") },
    note("n1", "new"),
  ]);
  expect(tools.proposalUnits(id)).toEqual([{ key: "slide:n1", members: ["slide:n1"], operations: [0, 1] }]);
  const refused = tools.accept(id, { units: ["slide:s1"] });
  expect(refused.ok).toBe(false);
  expect(!refused.ok && refused.errors[0]!.code).toBe("invalid-input");
  expect(!refused.ok && refused.errors[0]!.message).toContain("no part named slide:s1");
  expect(tools.proposalStatus(id).status).toBe("pending");
  expect(editor.deck.slides).toHaveLength(3);
});

it("records a partial accept that a host prepares, writes and commits itself", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const editor = new Editor(deck);
  const closed: { id: string; status: ClosedProposalStatus }[] = [];
  const host = createHostDeckTools(editor, { onProposalClosed: (id, status) => closed.push({ id, status }) });
  const id = proposeNotes(editor, host.tools, "Notes for two slides", [note("s1", "first"), note("s2", "second")]);
  // The host accepts through beginAccept, so a direct accept is refused whatever the selection.
  expect(host.tools.accept(id, { units: ["slide:s2"] }).ok).toBe(false);
  const selection = { units: ["slide:s2"], comment: "Only the second." };
  const prepared = host.prepare(id, [{ type: "setSlideProps", slideId: "s2", props: { notes: "second, measured" } }], selection);
  const acceptance = host.beginAccept(id, selection);
  try {
    expect(acceptance.commit(prepared)).toEqual({ ok: true });
  } finally {
    acceptance.release();
  }
  expect(notes(editor)).toEqual(["", "second, measured", ""]);
  const status = {
    status: "partially-accepted",
    version: editor.version,
    acceptedUnits: ["slide:s2"],
    declinedUnits: ["slide:s1"],
    comment: "Only the second.",
  };
  expect(host.tools.proposalStatus(id)).toEqual(status);
  expect(closed).toEqual([{ id, status }]);
});

it("offers alternatives, extends every one of them in a revision, and names the one the user accepted", () => {
  const { editor, tools } = setup();
  const created = propose(editor, tools, "Two wordings", {
    request: "Write the opening note",
    summary: "A short wording and a long one",
    variants: [
      { label: "Short", edits: [note("s1", "short")] },
      { label: "Long", edits: [note("s1", "the long wording")] },
    ],
  });
  expect(created.variants?.map((variant) => variant.label)).toEqual(["Short", "Long"]);
  expect(overview(tools).proposals).toEqual([
    {
      id: created.proposalId,
      label: "Two wordings",
      status: "pending",
      version: editor.version,
      request: "Write the opening note",
      summary: "A short wording and a long one",
      variants: ["Short", "Long"],
    },
  ]);
  // A revision extends each alternative and keeps the title of the first proposal.
  const revised = propose(editor, tools, "Also the second slide", {
    proposalId: created.proposalId,
    variants: [
      { label: "Short", edits: [note("s2", "s")] },
      { label: "Long", edits: [note("s2", "the second slide too")] },
    ],
  });
  const pending = tools.pending();
  expect(pending.map((p) => [p.id, p.label])).toEqual([[revised.proposalId, "Two wordings"]]);
  expect(pending[0]!.revisions).toEqual([
    { id: created.proposalId, label: "Two wordings", at: expect.any(Number) },
    { id: revised.proposalId, label: "Also the second slide", at: expect.any(Number) },
  ]);
  expect(tools.accept(revised.proposalId, { variant: 1 })).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["the long wording", "the second slide too", ""]);
  expect(tools.proposalStatus(revised.proposalId)).toEqual({ status: "accepted", version: editor.version, variant: "Long" });
  expect(overview(tools).outcomes).toEqual([
    { id: revised.proposalId, label: "Two wordings", status: "accepted", version: editor.version, variant: "Long" },
  ]);
});

it("names the alternative that holds a refused edit", () => {
  const { editor, tools } = setup();
  const input = (bad: unknown) => ({
    baseVersion: editor.version,
    label: "Two wordings",
    edits: [note("s1", "first")],
    variants: [
      { label: "Short", edits: [note("s2", "short")] },
      { label: "Long", edits: [bad] },
    ],
  });
  // The shape of an edit: the position of the argument the agent sent.
  const invalid = toolError<{ diagnostics: { path: (string | number)[] }[] }>(
    tools.execute("propose_edits", input({ type: "setSpeakerNotes", slideId: "s2", text: 5 })),
  );
  expect(invalid.code).toBe("invalid-input");
  expect(invalid.diagnostics.map((d) => d.path)).toEqual([["variants", 1, "edits", 0, "text"]]);
  // An edit that cannot be applied: the same position in words.
  const refused = toolError(tools.execute("propose_edits", input(note("missing", "gone"))));
  expect(refused.error).toContain("Cannot apply variants[1].edits[0]");
});

it("appends the plain edits of a revision to every alternative", () => {
  const { editor, tools } = setup();
  const created = propose(editor, tools, "Two wordings", {
    variants: [
      { label: "Short", edits: [note("s1", "short")] },
      { label: "Long", edits: [note("s1", "the long wording")] },
    ],
  });
  proposeNotes(editor, tools, "The same note on slide 2", [note("s2", "both")], { proposalId: created.proposalId });
  const pending = tools.pending()[0]!;
  expect(pending.variants.map((variant) => variant.proposal.preview!.slides.map((slide) => slide.notes ?? ""))).toEqual([
    ["short", "both", ""],
    ["the long wording", "both", ""],
  ]);
});

it("refuses to build on a proposal whose alternatives the user has not chosen between", () => {
  const { editor, tools } = setup();
  const created = propose(editor, tools, "Two wordings", {
    variants: [
      { label: "Short", edits: [note("s1", "short")] },
      { label: "Long", edits: [note("s1", "the long wording")] },
    ],
  });
  const refused = toolError(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "Build on it",
      after: created.proposalId,
      edits: [note("s2", "next")],
    }),
  );
  expect(refused.code).toBe("invalid-input");
  expect(refused.error).toContain("alternatives");
});

/** A base proposal and a continuation of it from another request. */
function continued() {
  const { editor, tools, closed } = setup();
  const base = proposeNotes(editor, tools, "Base", [note("s1", "base")]);
  const next = proposeNotes(editor, tools, "Continuation", [note("s2", "next")], { after: base });
  return { editor, tools, closed, base, next };
}

it("shows a continuation as the combined result and applies both when the user accepts it", () => {
  const { editor, tools, closed, base, next } = continued();
  const pending = tools.pending().find((p) => p.id === next)!;
  expect(pending.after).toBe(base);
  expect(pending.proposal.preview!.slides.map((slide) => slide.notes ?? "")).toEqual(["base", "next", ""]);
  expect(overview(tools).proposals?.find((p) => p.id === next)?.after).toBe(base);
  expect(tools.accept(next)).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["base", "next", ""]);
  expect(tools.proposalStatus(base)).toEqual({ status: "accepted", version: editor.version });
  expect(closed.map((event) => `${event.id}:${event.status.status}`)).toEqual([`${next}:accepted`, `${base}:accepted`]);
});

it("keeps a continuation pending on the version of the accept when the user accepts its base alone", () => {
  const { editor, tools, base, next } = continued();
  expect(tools.accept(base)).toEqual({ ok: true });
  expect(tools.proposalStatus(next)).toEqual({ status: "pending", version: editor.version });
  // Only its own edits are left to apply, on the document the accept made.
  expect(tools.proposal(next).preview!.slides.map((slide) => slide.notes ?? "")).toEqual(["base", "next", ""]);
  expect(tools.accept(next)).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["base", "next", ""]);
});

it("reports the pending proposals that change the same content, and tells a decision from the user's own editing", () => {
  const { editor, tools } = setup();
  const first = proposeNotes(editor, tools, "First", [note("s1", "one")]);
  const second = proposeNotes(editor, tools, "Second", [note("s1", "another")]);
  const elsewhere = proposeNotes(editor, tools, "Elsewhere", [note("s2", "other slide")]);
  expect(tools.proposalOverlaps(first)).toEqual([second]);
  expect(tools.proposalOverlaps(second)).toEqual([first]);
  expect(tools.proposalOverlaps(elsewhere)).toEqual([]);
  expect(overview(tools).proposals?.map((p) => p.overlapsWith)).toEqual([[second], [first], undefined]);

  // A view redraws when the editor tells it about the accept, so the cause is set by then, not after.
  const seen: unknown[] = [];
  const stop = editor.subscribe(() => seen.push(tools.proposalStatus(second)));
  expect(tools.accept(first)).toEqual({ ok: true });
  stop();
  expect(seen).toEqual([expect.objectContaining({ status: "needs-rebuild", cause: { acceptedProposal: first } })]);
  expect(tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild", cause: { acceptedProposal: first } });
  expect(tools.proposalStatus(elsewhere).status).toBe("pending");
  // Undoing the accept lets the other proposal apply again.
  expect(editor.undo()?.ok).toBe(true);
  expect(tools.proposalStatus(second).status).toBe("pending");

  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }] });
  expect(tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild", cause: { humanEdit: true } });
  expect(tools.proposalError(second).body.error).toContain("the user edited the same content");
});

it("does not call two proposals of one chain an overlap", () => {
  const { tools, base, next } = continued();
  expect(tools.proposalOverlaps(base)).toEqual([]);
  expect(tools.proposalOverlaps(next)).toEqual([]);
});

it("withdraws a proposal and reports the decisions an agent missed", () => {
  const { editor, tools, closed } = setup();
  const kept = proposeNotes(editor, tools, "Kept", [note("s1", "kept")]);
  const dropped = proposeNotes(editor, tools, "Dropped", [note("s2", "dropped")]);
  const gone = proposeNotes(editor, tools, "Withdrawn", [note("s3", "gone")]);
  tools.reject(dropped, { comment: "Not needed." });
  expect(toolValue(tools.execute("withdraw_proposal", { proposalId: gone, reason: "The user changed the request." }))).toEqual({
    proposalId: gone,
    status: "withdrawn",
    version: editor.version,
  });
  expect(tools.accept(kept)).toEqual({ ok: true });
  expect(closed.map((event) => `${event.id}:${event.status.status}`)).toEqual([
    `${dropped}:rejected`,
    `${gone}:withdrawn`,
    `${kept}:accepted`,
  ]);
  expect(overview(tools)).toMatchObject({
    outcomes: [
      { id: kept, label: "Kept", status: "accepted", version: editor.version },
      { id: gone, label: "Withdrawn", status: "withdrawn", reason: "The user changed the request." },
      { id: dropped, label: "Dropped", status: "rejected", comment: "Not needed." },
    ],
  });
  // Withdrawing a proposal that is no longer pending says what became of it instead.
  expect(toolError(tools.execute("withdraw_proposal", { proposalId: gone })).code).toBe("proposal-withdrawn");
});

it("reports every decision the store remembers, however many there are", () => {
  const { editor, tools } = setup();
  const decided: string[] = [];
  for (let i = 0; i < 25; i++) {
    const id = proposeNotes(editor, tools, `Note ${i}`, [note("s1", `note ${i}`)]);
    tools.reject(id, { comment: `Not this one (${i}).` });
    decided.push(id);
  }
  expect(overview(tools).outcomes?.map((outcome) => outcome.id)).toEqual([...decided].reverse());
});

it("refuses to accept an ID that a revision replaced and keeps the revision pending", () => {
  const { editor, tools } = setup();
  const first = proposeNotes(editor, tools, "First", [note("s1", "one")]);
  const revised = proposeNotes(editor, tools, "Revised", [note("s2", "two")], { proposalId: first });
  const refused = tools.accept(first);
  expect(refused.ok).toBe(false);
  expect(!refused.ok && refused.errors[0]!.code).toBe("proposal-replaced");
  expect(tools.proposalStatus(revised).status).toBe("pending");
  expect(notes(editor)).toEqual(["", "", ""]);
  expect(tools.accept(revised)).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["one", "two", ""]);
});

it("needs edits or alternatives, and keeps the two ways of revising apart", () => {
  const { editor, tools } = setup();
  const base = proposeNotes(editor, tools, "Base", [note("s1", "base")]);
  expect(toolError(tools.execute("propose_edits", { baseVersion: editor.version, label: "Nothing" })).code).toBe("invalid-input");
  const both = toolError(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "Both",
      proposalId: base,
      after: base,
      edits: [note("s2", "x")],
    }),
  );
  expect(both.error).toContain("without after");
});

const order = (editor: Editor) => editor.deck.slides.map((slide) => slide.id);

it("puts the new slide that the user accepted alone where the review showed it", () => {
  const { editor, tools } = setup();
  const id = proposeNotes(editor, tools, "Two slides", [
    { type: "insertSlide", index: 1, slide: createSlide("n1") },
    { type: "insertSlide", index: 2, slide: createSlide("n2") },
  ]);
  expect(tools.proposal(id).preview!.slides.map((slide) => slide.id)).toEqual(["s1", "n1", "n2", "s2", "s3"]);
  expect(tools.accept(id, { units: ["slide:n2"] })).toEqual({ ok: true });
  expect(order(editor)).toEqual(["s1", "n2", "s2", "s3"]);
});

it("moves a slide where the review showed it when the user declines the new slide beside it", () => {
  const { editor, tools } = setup();
  const id = proposeNotes(editor, tools, "Add and reorder", [
    { type: "insertSlide", index: 0, slide: createSlide("n1") },
    { type: "moveSlide", slideId: "s3", index: 1 },
  ]);
  expect(tools.proposal(id).preview!.slides.map((slide) => slide.id)).toEqual(["n1", "s3", "s1", "s2"]);
  const moved = tools.proposalUnits(id).find((unit) => unit.members.includes("order"))!;
  expect(tools.accept(id, { units: [moved.key] })).toEqual({ ok: true });
  expect(order(editor)).toEqual(["s3", "s1", "s2"]);
});

it("leaves what the editor derives, such as sections and page numbers, out of the parts the user chooses", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  deck.sections = [
    { id: "a", name: "A", slideIds: ["s1", "s2"] },
    { id: "b", name: "B", slideIds: ["s3"] },
  ];
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const id = proposeNotes(editor, tools, "New slide", [{ type: "insertSlide", index: 1, slide: createSlide("n1") }, note("n1", "x")]);
  // The new slide changes its section, which the editor derives again from the slide whenever it is accepted.
  expect(tools.proposalUnits(id).map((unit) => unit.key)).toEqual(["slide:n1"]);
  expect(tools.accept(id, { units: ["slide:n1"] })).toEqual({ ok: true });
  expect(tools.proposalStatus(id)).toEqual({ status: "accepted", version: editor.version });
  expect(editor.deck.sections?.map((section) => section.slideIds)).toEqual([["s1", "n1", "s2"], ["s3"]]);
  // Numbering the slides once more after a new one is derived too, so it makes no part of its own.
  const numbered = toolValue<{ proposalId: string }>(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "Numbers",
      edits: [{ type: "setPageNumbering", enabled: true }],
    }),
  ).proposalId;
  // Turning the numbers on puts a number on every slide, which shows only with the setting: one part.
  expect(tools.proposalUnits(numbered).map((unit) => unit.key)).toEqual(["slide:s1+slide:n1+slide:s2+slide:s3+deck"]);
  expect(tools.accept(numbered)).toEqual({ ok: true });
  // A slide added before the others renumbers them, which the editor derives from the new slide.
  const added = proposeNotes(editor, tools, "Another slide", [{ type: "insertSlide", index: 0, slide: createSlide("n2") }]);
  expect(tools.proposal(added).operations!.length).toBeGreaterThan(1);
  expect(tools.proposalUnits(added).map((unit) => unit.key)).toEqual(["slide:n2"]);
});

it("reads, revises and accepts a proposal whose first alternative no longer applies", () => {
  const { editor, tools } = setup();
  const created = propose(editor, tools, "Two places", {
    variants: [
      { label: "First slide", edits: [note("s1", "a")] },
      { label: "Second slide", edits: [note("s2", "b")] },
    ],
  }).proposalId;
  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }] });
  expect(tools.proposalStatus(created)).toEqual({ status: "pending", version: editor.version });
  // A read shows the alternative that still applies, and names it.
  const read = toolValue<{ proposalId: string; variant?: string }>(tools.execute("read_deck", { proposalId: created, slideId: "s2" }));
  expect(read).toMatchObject({ proposalId: created, status: "pending", variant: "Second slide" });
  expect(tools.proposal(created).preview!.slides.map((slide) => slide.notes ?? "")).toEqual(["mine", "b", ""]);
  // The alternative that no longer applies cannot be accepted; the other one could.
  expect(tools.accept(created, { variant: 0 })).toMatchObject({ ok: false, errors: [{ code: "invalid-selection" }] });
  // A revision extends the alternatives that apply and leaves out the other.
  const revised = toolValue<{ proposalId: string; droppedVariants?: string[] }>(
    tools.execute("propose_edits", { baseVersion: editor.version, label: "More", proposalId: created, edits: [note("s3", "c")] }),
  );
  expect(revised.droppedVariants).toEqual(["First slide"]);
  expect(tools.pending()[0]!.variants.map((variant) => variant.label)).toEqual(["Second slide"]);
  expect(tools.accept(revised.proposalId)).toEqual({ ok: true });
  expect(notes(editor)).toEqual(["mine", "b", "c"]);
});

it("says how many alternatives a revision extends when one no longer applies", () => {
  const { editor, tools } = setup();
  const created = propose(editor, tools, "Two places", {
    variants: [
      { label: "First slide", edits: [note("s1", "a")] },
      { label: "Second slide", edits: [note("s2", "b")] },
    ],
  }).proposalId;
  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }] });
  const refused = toolError(
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "More",
      proposalId: created,
      variants: [
        { label: "First slide", edits: [note("s3", "x")] },
        { label: "Second slide", edits: [note("s3", "y")] },
      ],
    }),
  );
  expect(refused.error).toBe(
    `Proposal ${created} has 1 alternative to extend. "First slide" no longer applies and is left out. Send 1 in variants, one for each of them in order.`,
  );
  expect(() => tools.proposal(proposeNotes(editor, tools, "One", [note("s3", "z")]), 1)).toThrow(
    "has 1 variant, so there is no alternative 1",
  );
});

it("keeps an accept as the cause of a rebuild when a listener edits the document before anyone reads a status", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  // A host that listens before the tools exist edits the document as soon as it hears of the accept.
  let reaction: unknown;
  editor.subscribe(({ origin }) => {
    if (origin !== "llm" || reaction) return;
    editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "mine" } }] });
    reaction = tools.proposalStatus(second);
  });
  const tools = createDeckTools(editor);
  const first = proposeNotes(editor, tools, "First", [note("s1", "one")]);
  const second = proposeNotes(editor, tools, "Second", [note("s1", "another")]);
  expect(tools.accept(first)).toEqual({ ok: true });
  expect(reaction).toMatchObject({ status: "needs-rebuild", cause: { acceptedProposal: first } });
  expect(tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild", cause: { acceptedProposal: first } });
});

it("drops the cause of a proposal that applied again, even when nobody read it then", () => {
  const { editor, tools } = setup();
  const first = proposeNotes(editor, tools, "First", [note("s1", "one")]);
  const second = proposeNotes(editor, tools, "Second", [note("s1", "another")]);
  expect(tools.accept(first)).toEqual({ ok: true });
  expect(editor.undo()?.ok).toBe(true);
  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "mine" } }] });
  expect(tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild", cause: { humanEdit: true } });
});

it("names the accept again when the user redoes it", () => {
  const { editor, tools } = setup();
  const first = proposeNotes(editor, tools, "First", [note("s1", "one"), note("s2", "two")]);
  const second = proposeNotes(editor, tools, "Second", [note("s1", "another")]);
  expect(tools.accept(first, { units: ["slide:s1"] })).toEqual({ ok: true });
  expect(editor.undo()?.ok).toBe(true);
  expect(tools.proposalStatus(second).status).toBe("pending");
  expect(editor.redo()?.ok).toBe(true);
  expect(tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild", cause: { acceptedProposal: first } });
});

it("takes the user's words, the agent's summary and alternatives at any length", () => {
  const { editor, tools } = setup();
  const long = "word ".repeat(1000);
  const created = propose(editor, tools, "Many ways", {
    request: long,
    summary: long,
    variants: Array.from({ length: 6 }, (_, i) => ({ label: `${long}${i}`, edits: [note("s1", `way ${i}`)] })),
  });
  expect(tools.pending()[0]).toMatchObject({ request: long, summary: long });
  expect(created.variants).toHaveLength(6);
  toolValue(tools.execute("withdraw_proposal", { proposalId: created.proposalId, reason: long }));
  expect(overview(tools).outcomes?.[0]).toMatchObject({ status: "withdrawn", reason: long });
});
