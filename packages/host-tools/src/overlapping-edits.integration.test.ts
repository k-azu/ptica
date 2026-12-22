// A person's edits that overlap with AI proposals in an editing UI, on the two ways the reference hosts keep a document:
// a ProposalSession whose Editor keeps the undo history (the playground), and a DocumentSession that writes through a
// host which keeps the undo history (VS Code). Whatever overlaps, the person's edits stay. A pending proposal may stop
// applying, and the tools then say why.
import { officeExtension } from "@ptica/extension-office";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  type Operation,
  type Proposal,
} from "@ptica/extension-office/model";
import { createProposalSession, type DeckTools } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { DocumentSession } from "./session.ts";

const sdk = createSlideSdk(officeExtension);

function sample(): Deck {
  const deck = createEmptyDeck();
  const body = createTextBox("body", createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("orig")])]));
  deck.slides.push(createSlide("A", [body]), createSlide("B"));
  return deck;
}

interface Host {
  tools: DeckTools;
  deck(): Deck;
  version(): number;
  edit(operations: Operation[]): Promise<void>;
  /**
   * Rejects with the reason when the proposal cannot be accepted. `measure` gives what a host that measures as it
   * accepts adds, as VS Code does. The playground measures as the tools make a proposal, so it adds nothing.
   */
  accept(id: string, measure?: (proposal: Proposal) => Promise<Operation[]>): Promise<void>;
  undo(): Promise<void>;
}

function playground(): Host {
  const session = createProposalSession({
    createEditor: (deck, options) => sdk.createEditor(sdk.storeDocument(deck, { validate: false }), options),
  });
  const editor = session.createEditor(sample());
  return {
    tools: session.tools,
    deck: () => editor.deck,
    version: () => editor.version,
    async edit(operations) {
      const result = editor.transact({ origin: "user", operations });
      if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
    },
    async accept(id) {
      const result = session.accept(id);
      if (!result.ok) throw new Error(result.errors.map((e) => e.code).join(" / "));
    },
    async undo() {
      editor.undo();
    },
  };
}

function vscode(): Host {
  const versions: Deck[] = [];
  const session = new DocumentSession(sdk, sample(), async (deck) => {
    versions.push(deck);
    return true;
  });
  versions.push(session.editor.deck);
  return {
    tools: session.tools,
    deck: () => session.editor.deck,
    version: () => session.editor.version,
    edit: (operations) => session.apply(operations, session.editor.version),
    accept: (id, measure) => session.accept(id, measure),
    async undo() {
      versions.pop();
      session.ingest(versions.at(-1)!);
    },
  };
}

const AI_TEXT: unknown[] = [{ type: "setPlainText", elementId: "body", text: "AI" }];
const notes = (slideId: string, value: string): Operation[] => [{ type: "setSlideProps", slideId, props: { notes: value } }];
const typing: Operation[] = [
  { type: "replaceText", elementId: "body", from: 0, to: 4, paragraphs: [createParagraph([createTextRun("human")])] },
];
const moving: Operation[] = [
  {
    type: "setElementProps",
    elementId: "body",
    props: { frame: { x: 50000, y: 0, cx: 1000000, cy: 500000, rot: 0, flipH: false, flipV: false } },
  },
];

/** The ID of the new proposal, or the code of the error. */
function propose(host: Host, edits: unknown[], baseVersion = host.version(), proposalId?: string, after?: string): string {
  const result = host.tools.execute("propose_edits", {
    baseVersion,
    label: "AI",
    edits,
    ...(proposalId ? { proposalId } : {}),
    ...(after ? { after } : {}),
  });
  return result.isError ? `error:${toolError(result).code}` : toolValue(result).proposalId;
}
function body(deck: Deck) {
  const element = deck.slides[0]!.elements.find((e) => e.id === "body");
  if (element?.type !== "shape" || !element.text) throw new Error("The text box is missing.");
  return element;
}
const text = (deck: Deck) =>
  body(deck)
    .text!.paragraphs.map((p) => p.inlines.map((inline) => ("text" in inline ? inline.text : "")).join(""))
    .join("\n");
const slideNotes = (deck: Deck, index: number) => deck.slides[index]!.notes ?? "";
const accepted = (host: Host, id: string) =>
  host.accept(id).then(
    () => true,
    () => false,
  );

// Each host refuses a proposal that conflicts with the person's edit with the status of the proposal, which names the
// cause and the conflict.
describe.each([
  ["a ProposalSession", playground, "proposal-needs-rebuild"],
  ["a DocumentSession", vscode, "proposal-needs-rebuild"],
])("overlapping edits with %s", (_, make, stale) => {
  it.each([
    ["another slide", notes("B", "human"), 1],
    ["another value of the same slide", notes("A", "human"), 0],
  ])("keeps both a proposal and the person's edit of %s", async (_name, edit, slide) => {
    const host = make();
    const id = propose(host, AI_TEXT);
    await host.edit(edit);
    await host.accept(id);
    expect(text(host.deck())).toBe("AI");
    expect(slideNotes(host.deck(), slide)).toBe("human");
  });

  it("keeps the person's edit of the same text and refuses the proposal", async () => {
    const host = make();
    const id = propose(host, AI_TEXT);
    await host.edit(typing);
    await expect(host.accept(id)).rejects.toThrow(stale);
    expect(text(host.deck())).toBe("human");
    expect(host.tools.proposalStatus(id)).toMatchObject({ status: "needs-rebuild" });
  });

  it("keeps the person's move of the element a proposal rewrites", async () => {
    const host = make();
    const id = propose(host, AI_TEXT);
    await host.edit(moving);
    const ok = await accepted(host, id);
    // Refusing the proposal is allowed and counted, since the edits are independent. Losing the move is not.
    expect(body(host.deck()).frame.x).toBe(50000);
    expect(text(host.deck())).toBe(ok ? "AI" : "orig");
    expect(host.tools.proposalStatus(id)).toMatchObject({ status: ok ? "accepted" : "needs-rebuild" });
  });

  it("accepts a proposal on the version that the AI read when the person edited something else", async () => {
    const host = make();
    host.tools.execute("read_deck", {});
    await host.edit(notes("B", "human"));
    await host.accept(propose(host, notes("A", "agent"), 0));
    expect(slideNotes(host.deck(), 0)).toBe("agent");
    expect(slideNotes(host.deck(), 1)).toBe("human");
  });

  it("refuses a proposal on the version that the AI read when the person changed the same text", async () => {
    const host = make();
    host.tools.execute("read_deck", {});
    await host.edit(typing);
    expect(propose(host, AI_TEXT, 0)).toBe("error:edit-conflict");
    expect(text(host.deck())).toBe("human");
  });

  it("keeps a proposal accepted when the person undoes its accept", async () => {
    const host = make();
    const id = propose(host, AI_TEXT);
    await host.accept(id);
    const acceptedVersion = host.version();
    await host.undo();
    expect(text(host.deck())).toBe("orig");
    // Accepted is the fact that the proposal was committed at that version.
    expect(host.tools.proposalStatus(id)).toEqual({ status: "accepted", version: acceptedVersion });
    const read = toolValue(host.tools.execute("read_deck", { proposalId: id, slideId: "A", includeModel: true }));
    expect(read).toMatchObject({ status: "accepted", acceptedVersion, version: host.version() });
    expect(text({ ...host.deck(), slides: [read.slide] })).toBe("AI");
    expect(propose(host, notes("A", "agent"), host.version(), id)).toBe("error:proposal-accepted");
  });

  it("accepts the other proposals that still apply after one is accepted", async () => {
    const host = make();
    const first = propose(host, AI_TEXT);
    const second = propose(host, [{ type: "setPlainText", elementId: "body", text: "AI2" }], 0);
    const third = propose(host, notes("B", "agent"), 0);
    await host.accept(first);
    expect(host.tools.proposalStatus(second)).toMatchObject({ status: "needs-rebuild" });
    await host.accept(third);
    expect(text(host.deck())).toBe("AI");
    expect(slideNotes(host.deck(), 1)).toBe("agent");
  });

  it("keeps a continuation of the same text waiting when the person accepts its base alone, measured as it is accepted", async () => {
    const host = make();
    const base = propose(host, [{ type: "setPlainText", elementId: "body", text: "A much longer text from the AI" }]);
    const next = propose(host, AI_TEXT, host.version(), undefined, base);
    // The text grew, so the host's measurement makes the box taller, as VS Code measures an autofit box.
    const taller = async (proposal: Proposal): Promise<Operation[]> => [
      {
        type: "setElementProps",
        elementId: "body",
        props: { frame: { ...body(proposal.preview!).frame, cy: 900000 } },
        preserveLayout: true,
      },
    ];
    await host.accept(base, taller);
    expect(host.tools.proposalStatus(next)).toEqual({ status: "pending", version: host.version() });
    await host.accept(next);
    expect(text(host.deck())).toBe("AI");
  });

  it("stops only the proposals built on an edit that the person undoes", async () => {
    const host = make();
    await host.edit(typing);
    const onText = propose(host, [{ type: "setPlainText", elementId: "body", text: "human and AI" }]);
    const elsewhere = propose(host, notes("B", "agent"));
    await host.undo();
    expect(text(host.deck())).toBe("orig");
    expect(host.tools.proposalStatus(onText)).toMatchObject({ status: "needs-rebuild" });
    await host.accept(elsewhere);
    expect(slideNotes(host.deck(), 1)).toBe("agent");
  });
});
