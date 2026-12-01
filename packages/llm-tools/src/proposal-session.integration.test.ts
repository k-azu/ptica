import { createEmptyDeck, createSlide, type Deck, type Proposal } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { createProposalSession, type ProposalView } from "./index.ts";

function deck(): Deck {
  const value = createEmptyDeck();
  value.slides.push(createSlide("s"));
  return value;
}

function propose(session: ReturnType<typeof createProposalSession>, version: number) {
  session.tools.execute("read_deck", {});
  expect(
    session.tools.execute("propose_edits", { baseVersion: version, label: "提案", edits: [{ type: "addSlide", id: "added" }] }).isError,
  ).toBe(false);
  return session.tools.pending()[0]!.id;
}

function view(): ProposalView & { shown: (Proposal | null)[] } {
  const value = {
    previewId: null as string | null,
    shown: [] as (Proposal | null)[],
    showProposal(proposal: { id: string; proposal: Proposal } | null) {
      value.previewId = proposal?.id ?? null;
      value.shown.push(proposal?.proposal ?? null);
    },
  };
  return value;
}

it("画面なしでも提案して確定できる", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const id = propose(session, editor.version);
  expect(editor.deck.slides).toHaveLength(1);
  expect(session.accept(id).ok).toBe(true);
  expect(editor.deck.slides).toHaveLength(2);
});

it("つないだ画面へ表示し、確定と破棄で閉じる", () => {
  const session = createProposalSession();
  const editor = session.createEditor(deck());
  const screen = view();
  session.attach(screen);
  const id = propose(session, editor.version);
  expect(screen.previewId).toBe(id);
  session.reject(id);
  expect(screen.previewId).toBeNull();
  const next = propose(session, editor.version);
  session.tools.accept(next);
  expect(screen.previewId).toBeNull();
});

it("確定に失敗した理由を画面へ示す", () => {
  const session = createProposalSession();
  session.createEditor(deck());
  const setStatus = vi.fn();
  session.attach({ ...view(), setStatus });
  expect(session.accept("missing").ok).toBe(false);
  expect(setStatus).toHaveBeenCalledOnce();
});

it("Editorを作る前のtoolの利用はエラーにする", () => {
  expect(() => createProposalSession().tools).toThrow("createEditor");
});
