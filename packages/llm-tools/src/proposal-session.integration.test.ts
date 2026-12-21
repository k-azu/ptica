import type { Editor } from "@ptica/core/app-api";
import { createEmptyDeck, createSlide, type Deck, type Proposal } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { createProposalSession, type ProposalSessionEvent, type ProposalView } from "./index.ts";

function deck(): Deck {
  const value = createEmptyDeck();
  value.slides.push(createSlide("s"));
  return value;
}

function propose(session: ReturnType<typeof createProposalSession>, version: number, id = "added", proposalId?: string) {
  session.tools.execute("read_deck", {});
  const result = session.tools.execute("propose_edits", {
    baseVersion: version,
    label: "提案",
    ...(proposalId ? { proposalId } : {}),
    edits: [{ type: "addSlide", id }],
  });
  expect(result.isError, result.content).toBe(false);
  return session.tools.pending().at(-1)!.id;
}

type Call = { id: string | null; proposal: Proposal | null; options: { whenIdle?: boolean; stay?: boolean } };

/** A view that refuses a proposal shown with whenIdle while it is not idle, as SlideCanvas does. */
function view(): ProposalView & { idle: boolean; calls: Call[]; setStatus: ReturnType<typeof vi.fn> } {
  const value = {
    previewId: null as string | null,
    idle: true,
    calls: [] as Call[],
    setStatus: vi.fn(),
    showProposal(proposal: { id: string; proposal: Proposal } | null, options: Call["options"] = {}) {
      value.calls.push({ id: proposal?.id ?? null, proposal: proposal?.proposal ?? null, options });
      if (proposal && proposal.id !== value.previewId && options.whenIdle && !(value.idle && value.previewId === null)) return false;
      value.previewId = proposal?.id ?? null;
      return true;
    },
  };
  return value;
}

function slideIds(proposal: Proposal | null | undefined): string[] | undefined {
  return proposal?.preview?.slides.map((slide) => slide.id);
}

function insertSlide(editor: Editor, id: string) {
  const result = editor.transact({ operations: [{ type: "insertSlide", index: editor.deck.slides.length, slide: createSlide(id) }] });
  expect(result.ok).toBe(true);
}

/** Lets the session look at the shown proposal after a change of the document. */
const settled = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

it("proposes and accepts without a view", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const id = propose(session, editor.version);
  expect(editor.deck.slides).toHaveLength(1);
  expect(session.accept(id).ok).toBe(true);
  expect(editor.deck.slides).toHaveLength(2);
});

it("shows a proposal that arrives in the view, and closes it when it is rejected or accepted", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const id = propose(session, editor.version);
  expect(screen.previewId).toBe(id);
  session.reject(id);
  expect(screen.previewId).toBeNull();
  expect(screen.calls.at(-1)).toEqual({ id: null, proposal: null, options: { stay: false } });
  const next = propose(session, editor.version);
  // Accepting through the tools directly closes the view the same way, and keeps the slide it shows.
  session.tools.accept(next);
  expect(screen.previewId).toBeNull();
  expect(screen.calls.at(-1)).toEqual({ id: null, proposal: null, options: { stay: true } });
});

it("shows a proposal that arrives only while the view is idle, and tells about it either way", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const events: ProposalSessionEvent[] = [];
  session.subscribe((event) => events.push(event));
  screen.idle = false;
  const waiting = propose(session, editor.version, "first");
  expect(screen.calls.at(-1)?.options).toEqual({ whenIdle: true });
  expect(screen.previewId).toBeNull();
  screen.idle = true;
  const shown = propose(session, editor.version, "second");
  expect(screen.previewId).toBe(shown);
  // A proposal shown already counts as busy, so a third one does not replace it.
  const third = propose(session, editor.version, "third");
  expect(screen.previewId).toBe(shown);
  expect(session.tools.pending().map((p) => p.id)).toEqual([waiting, shown, third]);
  session.reject(waiting);
  expect(events).toEqual([
    { kind: "proposal", id: waiting, label: "提案", shown: false },
    { kind: "proposal", id: shown, label: "提案", shown: true },
    { kind: "proposal", id: third, label: "提案", shown: false },
    { kind: "closed", id: waiting, status: { status: "rejected" } },
  ]);
});

it("previews a pending proposal on the current version of the document", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  screen.idle = false;
  const id = propose(session, editor.version);
  insertSlide(editor, "edited");
  expect(session.preview(id)).toBe(true);
  expect(screen.previewId).toBe(id);
  expect(screen.calls.at(-1)?.proposal?.version).toBe(editor.version);
  expect(slideIds(screen.calls.at(-1)?.proposal)).toEqual(["s", "edited", "added"]);
  expect(session.preview(null)).toBe(true);
  expect(screen.previewId).toBeNull();
});

it("does not preview a proposal that no longer applies", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  screen.idle = false;
  const id = propose(session, editor.version);
  insertSlide(editor, "added");
  const calls = screen.calls.length;
  expect(session.preview(id)).toBe(false);
  expect(session.preview("missing")).toBe(false);
  expect(screen.calls).toHaveLength(calls);
  expect(session.tools.proposalStatus(id).status).toBe("needs-rebuild");
});

it("shows the shown proposal on each new version, and closes it with the reason when it no longer applies", async () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const id = propose(session, editor.version);
  insertSlide(editor, "edited");
  await settled();
  expect(screen.previewId).toBe(id);
  expect(screen.calls.at(-1)).toMatchObject({ id, options: {} });
  expect(slideIds(screen.calls.at(-1)?.proposal)).toEqual(["s", "edited", "added"]);
  insertSlide(editor, "added");
  await settled();
  expect(screen.previewId).toBeNull();
  expect(screen.calls.at(-1)).toEqual({ id: null, proposal: null, options: {} });
  expect(screen.setStatus).toHaveBeenCalledOnce();
  expect(screen.setStatus.mock.calls[0]![1]).toBe(true);
  // The proposal stays pending, so the person can still discard it from the list.
  expect(session.tools.pending().map((p) => p.id)).toEqual([id]);
});

it("accepts the shown proposal on the current version and stays on the slide", async () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const id = propose(session, editor.version);
  insertSlide(editor, "edited");
  expect(session.accept(id).ok).toBe(true);
  expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["s", "edited", "added"]);
  expect(screen.calls.at(-1)).toEqual({ id: null, proposal: null, options: { stay: true } });
  await settled();
  expect(screen.calls.at(-1)).toEqual({ id: null, proposal: null, options: { stay: true } });
  expect(screen.setStatus).not.toHaveBeenCalled();
});

it("tells why accepting failed and closes the proposal that no longer applies", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  expect(session.accept("missing").ok).toBe(false);
  expect(screen.setStatus).toHaveBeenCalledOnce();
  const id = propose(session, editor.version);
  // Accept before the session looks at the change.
  insertSlide(editor, "added");
  expect(session.accept(id).ok).toBe(false);
  expect(screen.setStatus).toHaveBeenCalledTimes(2);
  expect(screen.previewId).toBeNull();
  expect(session.tools.pending().map((p) => p.id)).toEqual([id]);
});

it("shows a revision of the shown proposal in its place", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const id = propose(session, editor.version, "first");
  const calls = screen.calls.length;
  const revision = propose(session, editor.version, "second", id);
  expect(revision).not.toBe(id);
  expect(screen.previewId).toBe(revision);
  expect(screen.calls.slice(calls)).toEqual([{ id: revision, proposal: expect.anything(), options: {} }]);
});

it("ignores the proposals of the tools of an earlier editor", () => {
  const session = createProposalSession();
  session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const earlier = session.tools;
  const editor = session.createEditor(deck());
  const id = propose(session, editor.version);
  expect(screen.previewId).toBe(id);
  // Both tools number their proposals from p1.
  earlier.execute("read_deck", {});
  expect(earlier.execute("propose_edits", { baseVersion: 0, label: "old", edits: [{ type: "addSlide", id: "x" }] }).isError).toBe(false);
  const old = earlier.pending()[0]!.id;
  expect(old).toBe(id);
  earlier.reject(old);
  expect(screen.previewId).toBe(id);
  expect(screen.calls.filter((call) => call.proposal?.input.label === "old")).toEqual([]);
});

it("throws when the tools are used before the editor is created", () => {
  expect(() => createProposalSession().tools).toThrow("createEditor");
});
