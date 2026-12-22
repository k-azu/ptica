// A proposal that builds on another pending one (after): what the user sees and applies when the base is accepted
// whole or in part, revised, withdrawn or being accepted, and what every host reads while that happens.
import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { type ClosedProposalStatus, createDeckTools, createHostDeckTools, type DeckTools, proposalListInput } from "./index.ts";

function setup(onClosed?: (tools: DeckTools, id: string, status: ClosedProposalStatus) => void) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const editor = new Editor(deck);
  const tools: DeckTools = createDeckTools(editor, { onProposalClosed: (id, status) => onClosed?.(tools, id, status) });
  return { editor, tools };
}

/** Speaker notes make a change that belongs to one slide and that a test can read back as a string. */
const note = (slideId: string, text: string) => ({ type: "setSpeakerNotes", slideId, text });
const notes = (editor: Editor) => editor.deck.slides.map((slide) => slide.notes ?? "");
const order = (editor: Editor) => editor.deck.slides.map((slide) => slide.id);
const userNote = (editor: Editor, slideId: string, text: string) =>
  editor.transact({ origin: "user", operations: [{ type: "setSlideProps", slideId, props: { notes: text } }] });

function propose(editor: Editor, tools: DeckTools, label: string, input: Record<string, unknown>): string {
  return toolValue<{ proposalId: string }>(tools.execute("propose_edits", { baseVersion: editor.version, label, ...input })).proposalId;
}

/** A base proposal and a continuation of it from another request. */
function continued(onClosed?: Parameters<typeof setup>[0]) {
  const { editor, tools } = setup(onClosed);
  const base = propose(editor, tools, "Base", { edits: [note("s1", "base")] });
  const next = propose(editor, tools, "Continuation", { edits: [note("s2", "next")], after: base });
  return { editor, tools, base, next };
}

it("keeps the user's edit when the base of a continuation that the edit broke is accepted", () => {
  const { editor, tools, base, next } = continued();
  userNote(editor, "s2", "mine");
  expect(tools.proposalStatus(next)).toMatchObject({ status: "needs-rebuild", cause: { humanEdit: true } });
  expect(tools.accept(base)).toEqual({ ok: true });
  // The continuation's own edit still meets the user's edit on the document the accept made.
  expect(tools.proposalStatus(next)).toMatchObject({
    status: "needs-rebuild",
    cause: { humanEdit: true },
    conflicts: [{ code: "concurrent-edit", target: "slide:s2" }],
  });
  expect(tools.accept(next)).toMatchObject({ ok: false, errors: [{ code: "proposal-needs-rebuild" }] });
  expect(notes(editor)).toEqual(["base", "mine", ""]);
});

it("places a continuation's new slide where the review showed it after the user accepts part of its base", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "A slide and a note", {
    edits: [{ type: "insertSlide", index: 1, slide: createSlide("n1") }, note("s3", "base")],
  });
  const next = propose(editor, tools, "A slide after it", {
    edits: [{ type: "insertSlide", index: 2, slide: createSlide("n2") }],
    after: base,
  });
  expect(tools.proposal(next).preview!.slides.map((slide) => slide.id)).toEqual(["s1", "n1", "n2", "s2", "s3"]);
  expect(tools.accept(base, { units: ["slide:s3"] })).toEqual({ ok: true });
  // n2 came after s1 and before s2 in the review, and still does without the declined n1.
  expect(tools.proposalStatus(next)).toEqual({ status: "pending", version: editor.version });
  expect(tools.proposal(next).preview!.slides.map((slide) => slide.id)).toEqual(["s1", "n2", "s2", "s3"]);
  expect(tools.accept(next)).toEqual({ ok: true });
  expect(order(editor)).toEqual(["s1", "n2", "s2", "s3"]);
});

it("asks for a rebuild, naming the base, when the continuation builds on a part of the base the user declined", () => {
  const { editor, tools } = setup();
  const base = propose(editor, tools, "A slide and a note", {
    edits: [{ type: "insertSlide", index: 3, slide: createSlide("n1") }, note("s1", "base")],
  });
  const next = propose(editor, tools, "Notes on the new slide", { edits: [note("n1", "on the new slide")], after: base });
  expect(tools.accept(base, { units: ["slide:s1"] })).toEqual({ ok: true });
  expect(tools.proposalStatus(next)).toMatchObject({ status: "needs-rebuild", cause: { base, change: "partially-accepted" } });
  const error = tools.proposalError(next).body;
  expect(error.error).toContain(`the user accepted only part of proposal ${base}`);
  expect(error.error).toContain("Do not propose the declined parts again");
});

it("tells the editor's listeners and onProposalClosed the final state of a chain the user accepts", () => {
  const seen: string[] = [];
  const read = (tools: DeckTools, when: string) => {
    const states = tools.pending().map((p) => `${p.id}:${tools.proposalStatus(p.id).status}`);
    const list = proposalListInput(tools);
    seen.push(`${when} pending=[${states.join(",")}] rebuild=${list.rebuild.length} waiting=${list.items.length}`);
  };
  const { editor, tools, base, next } = continued((t, id) => read(t, `closed ${id}`));
  const third = propose(editor, tools, "Third", { edits: [note("s3", "third")], after: next });
  const stop = editor.subscribe(() => read(tools, "listener"));
  // Accepting the middle step applies the base with it; the step after it stands on its own and still waits.
  expect(tools.accept(next)).toEqual({ ok: true });
  stop();
  expect(seen).toEqual([
    `listener pending=[${third}:pending] rebuild=0 waiting=1`,
    `closed ${next} pending=[${third}:pending] rebuild=0 waiting=1`,
    `closed ${base} pending=[${third}:pending] rebuild=0 waiting=1`,
  ]);
  expect(tools.proposalStatus(base)).toEqual({ status: "accepted", version: editor.version });
  expect(tools.proposal(third).preview!.slides.map((slide) => slide.notes ?? "")).toEqual(["base", "next", "third"]);
});

it("keeps a continuation waiting, at every notification, when the user accepts its base alone", () => {
  const seen: string[] = [];
  const { editor, tools, base, next } = continued((t, id) => seen.push(`closed ${id}: ${t.proposalStatus(next).status}`));
  const stop = editor.subscribe(() => seen.push(`listener: ${tools.proposalStatus(next).status}`));
  expect(tools.accept(base)).toEqual({ ok: true });
  stop();
  expect(seen).toEqual(["listener: pending", `closed ${base}: pending`]);
});

it("blames the person's edit, not the accepted base, when an edit during the accept's notification stops a continuation", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  // A listener that came before the tools edits as it hears of the accept, so the tools first read the later version.
  editor.subscribe((event) => {
    if (event.version === 1) userNote(editor, "s2", "mine");
  });
  const tools = createDeckTools(editor);
  const base = propose(editor, tools, "Base", { edits: [note("s1", "base")] });
  const next = propose(editor, tools, "Continuation", { edits: [note("s2", "next")], after: base });
  expect(tools.accept(base)).toEqual({ ok: true });
  expect(tools.proposalStatus(next)).toMatchObject({ status: "needs-rebuild", cause: { humanEdit: true } });
});

it("names the base as accepted when what the host wrote with it stops its continuation", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  const host = createHostDeckTools(editor);
  const base = propose(editor, host.tools, "Base", { edits: [note("s1", "base")] });
  const next = propose(editor, host.tools, "Continuation", { edits: [note("s2", "next")], after: base });
  const acceptance = host.beginAccept(base);
  try {
    expect(acceptance.commit(host.prepare(base, [{ type: "deleteSlide", slideId: "s2" }]))).toEqual({ ok: true });
  } finally {
    acceptance.release();
  }
  expect(host.tools.proposalStatus(next)).toMatchObject({ status: "needs-rebuild", cause: { base, change: "accepted" } });
  const error = host.tools.proposalError(next).body.error;
  expect(error).toContain(`the user accepted proposal ${base}, which it continues`);
  expect(error).not.toContain("do not redo");
});

it("keeps the whole chain while a host accepts a continuation", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  const host = createHostDeckTools(editor);
  const base = propose(editor, host.tools, "Base", { edits: [note("s1", "base")] });
  const next = propose(editor, host.tools, "Continuation", { edits: [note("s2", "next")], after: base });
  const prepared = host.prepare(next, []);
  const acceptance = host.beginAccept(next);
  try {
    // The host is writing the file: nothing may close or revise the base it applies.
    const withdrawn = toolError(host.tools.execute("withdraw_proposal", { proposalId: base, reason: "stale" }));
    expect(withdrawn.code).toBe("proposal-busy");
    expect(withdrawn.error).toContain(`together with proposal ${next}`);
    expect(() => host.tools.reject(base)).toThrow(expect.objectContaining({ body: expect.objectContaining({ code: "proposal-busy" }) }));
    const revised = toolError(
      host.tools.execute("propose_edits", { baseVersion: editor.version, label: "More", proposalId: base, edits: [note("s1", "more")] }),
    );
    expect(revised.code).toBe("proposal-busy");
    expect(() => host.beginAccept(base)).toThrow(expect.objectContaining({ body: expect.objectContaining({ code: "proposal-busy" }) }));
    expect(acceptance.commit(prepared)).toEqual({ ok: true });
  } finally {
    acceptance.release();
  }
  expect(notes(editor)).toEqual(["base", "next"]);
  expect([host.tools.proposalStatus(base).status, host.tools.proposalStatus(next).status]).toEqual(["accepted", "accepted"]);
});

it("refuses to accept a continuation whose base a revision replaced, through the tools and through a host", () => {
  const { editor, tools, base, next } = continued();
  propose(editor, tools, "Revised base", { edits: [note("s3", "also")], proposalId: base });
  expect(tools.accept(next)).toMatchObject({ ok: false, errors: [{ code: "proposal-needs-rebuild" }] });
  expect(notes(editor)).toEqual(["", "", ""]);

  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  const hostEditor = new Editor(deck);
  const host = createHostDeckTools(hostEditor);
  const hostBase = propose(hostEditor, host.tools, "Base", { edits: [note("s1", "base")] });
  const hostNext = propose(hostEditor, host.tools, "Continuation", { edits: [note("s2", "next")], after: hostBase });
  propose(hostEditor, host.tools, "Revised base", { edits: [note("s3", "also")], proposalId: hostBase });
  expect(() => host.beginAccept(hostNext)).toThrow(
    expect.objectContaining({ body: expect.objectContaining({ code: "proposal-needs-rebuild" }) }),
  );
  expect(() => host.prepare(hostNext, [])).toThrow(
    expect.objectContaining({ body: expect.objectContaining({ code: "proposal-needs-rebuild" }) }),
  );
});

it("asks a continuation to be rebuilt on the revision when a revision replaces its base", () => {
  const { editor, tools, base, next } = continued();
  const revised = propose(editor, tools, "Revised base", { edits: [note("s3", "also")], proposalId: base });
  expect(tools.proposalStatus(next)).toEqual({
    status: "needs-rebuild",
    version: editor.version,
    cause: { base, change: "revised" },
    conflicts: [],
  });
  expect(tools.proposalError(next).body.error).toContain(`proposal ${base}, which it continues, was revised as ${revised}`);
  expect(tools.proposalStatus(revised).status).toBe("pending");
  // The revision has no continuation of its own, so a new one can build on it.
  expect(propose(editor, tools, "Rebuilt", { edits: [note("s2", "next")], after: revised })).toBeDefined();
});

it("advises building on a base's revision only while the revision is pending", () => {
  for (const decide of ["accept", "reject"] as const) {
    const { editor, tools, base, next } = continued();
    const revised = propose(editor, tools, "Revised base", { edits: [note("s3", "also")], proposalId: base });
    if (decide === "accept") expect(tools.accept(revised)).toEqual({ ok: true });
    else tools.reject(revised);
    const error = tools.proposalError(next).body.error;
    expect(error).toContain(`was revised as ${revised}, whose status is now "${decide === "accept" ? "accepted" : "rejected"}"`);
    expect(error).not.toContain("with after");
    // The advice the error gave before the decision is now refused, so it no longer gives it.
    const rebuilt = toolError(
      tools.execute("propose_edits", { baseVersion: editor.version, label: "Rebuilt", after: revised, edits: [note("s2", "next")] }),
    );
    expect(rebuilt.code).toBe(decide === "accept" ? "proposal-accepted" : "proposal-rejected");
  }
});

it("closes a continuation with the base the user discarded, or with the base the agent withdrew without blaming the user", () => {
  const closed: string[] = [];
  const rejected = continued((_, id, status) => closed.push(`${id}:${status.status}`));
  rejected.tools.reject(rejected.base, { comment: "Not this way." });
  expect(rejected.tools.proposalStatus(rejected.next)).toEqual({ status: "base-rejected", base: rejected.base });
  expect(rejected.tools.proposalError(rejected.next).body).toMatchObject({ code: "proposal-base-rejected" });
  expect(rejected.tools.proposalError(rejected.next).body.error).toContain("which the user discarded");

  const withdrawn = continued((_, id, status) => closed.push(`${id}:${status.status}`));
  toolValue(withdrawn.tools.execute("withdraw_proposal", { proposalId: withdrawn.base, reason: "Out of date." }));
  expect(withdrawn.tools.proposalStatus(withdrawn.next)).toEqual({ status: "base-withdrawn", base: withdrawn.base });
  const error = withdrawn.tools.proposalError(withdrawn.next).body;
  expect(error.code).toBe("proposal-base-withdrawn");
  expect(error.error).toContain("which you withdrew; the user decided nothing");
  expect(proposalListInput(withdrawn.tools).history.map((decision) => decision.result)).toEqual(["base-withdrawn", "withdrawn"]);
  expect(closed).toEqual([
    `${rejected.base}:rejected`,
    `${rejected.next}:base-rejected`,
    `${withdrawn.base}:withdrawn`,
    `${withdrawn.next}:base-withdrawn`,
  ]);
});

it("closes every step of a chain before onProposalClosed tells of any of them", () => {
  for (const close of ["reject", "withdraw"] as const) {
    const seen: string[] = [];
    const { editor, tools, base, next } = continued((t, id) =>
      seen.push(
        `${id}: ${[base, next, third].map((step) => t.proposalStatus(step).status).join(",")} list=${proposalListInput(t).items.length}`,
      ),
    );
    const third = propose(editor, tools, "Third", { edits: [note("s3", "third")], after: next });
    if (close === "reject") tools.reject(base);
    else toolValue(tools.execute("withdraw_proposal", { proposalId: base }));
    const states = close === "reject" ? "rejected,base-rejected,base-rejected" : "withdrawn,base-withdrawn,base-withdrawn";
    expect(seen).toEqual([`${base}: ${states} list=0`, `${next}: ${states} list=0`, `${third}: ${states} list=0`]);
  }
});

it("refuses a second continuation of one base and names the last step of its chain", () => {
  const { editor, tools, base, next } = continued();
  const third = propose(editor, tools, "Third", { edits: [note("s3", "third")], after: next });
  for (const named of [base, next]) {
    const refused = toolError<{ proposal: { continuation: string; last: string } }>(
      tools.execute("propose_edits", { baseVersion: editor.version, label: "Another", after: named, edits: [note("s3", "x")] }),
    );
    expect(refused.code).toBe("proposal-continued");
    expect(refused.proposal).toMatchObject({ last: third });
    expect(refused.error).toContain(`after: "${third}"`);
  }
  // The last step takes a continuation.
  expect(propose(editor, tools, "Fourth", { edits: [note("s1", "fourth")], after: third })).toBeDefined();
  // Building on a pending proposal names that in its error about the version.
  const stale = toolError(tools.execute("propose_edits", { baseVersion: 0, label: "Old", after: third, edits: [note("s1", "x")] }));
  expect(stale.error).not.toContain("revision");
});

it("advises the agent by the cause of a rebuild", () => {
  const { editor, tools } = setup();
  const first = propose(editor, tools, "First", { edits: [note("s1", "one")] });
  const second = propose(editor, tools, "Second", { edits: [note("s1", "another")] });
  const third = propose(editor, tools, "Third", { edits: [note("s2", "third")] });
  expect(tools.accept(first)).toEqual({ ok: true });
  const declined = tools.proposalError(second).body.error;
  expect(declined).toContain(`the user accepted proposal ${first}`);
  expect(declined).toContain("do not redo this one");
  userNote(editor, "s2", "mine");
  const edited = tools.proposalError(third).body.error;
  expect(edited).toContain("the user edited the same content");
  expect(edited).toContain("Keep the user's edit");
  expect(edited).not.toContain("do not redo");
});
