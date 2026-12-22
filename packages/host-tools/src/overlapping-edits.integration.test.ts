// A person's edits that overlap with an agent's writes, on the two ways the reference hosts keep a document: an Editor in
// the same process that keeps the undo history (the playground), and a DocumentSession that writes through a host which
// keeps the undo history (VS Code). Whatever overlaps, the person's edits stay, and the agent learns what changed.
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
} from "@ptica/extension-office/model";
import { type ChangeEntry, createDeckTools, type ToolOutcome } from "@ptica/llm-tools";
import { createSlideSdk } from "@ptica/sdk";
import { describe, expect, it } from "vitest";
import { DocumentSession } from "./session.ts";

const sdk = createSlideSdk(officeExtension);

function sample(): Deck {
  const deck = createEmptyDeck();
  const body = createTextBox("body", createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("orig")])]));
  deck.slides.push(createSlide("A", [body]), createSlide("B"));
  return deck;
}

interface Host {
  call(name: string, input: unknown): Promise<ToolOutcome>;
  changes(): ChangeEntry[];
  deck(): Deck;
  version(): number;
  edit(operations: Operation[]): Promise<void>;
  /** The person takes a change back. */
  revert(id: string): Promise<boolean>;
  undo(): Promise<void>;
}

function playground(): Host {
  const editor = sdk.createEditor(sdk.storeDocument(sample(), { validate: false }));
  const tools = createDeckTools(editor);
  return {
    call: (name, input) => tools.runAsync(name, input, {}),
    changes: () => tools.changes.list(),
    deck: () => editor.deck,
    version: () => editor.version,
    async edit(operations) {
      const result = editor.transact({ origin: "user", operations });
      if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
    },
    revert: async (id) => tools.changes.revert(id),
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
    call: (name, input) => session.run(name, input),
    changes: () => session.changes.list(),
    deck: () => session.editor.deck,
    version: () => session.editor.version,
    edit: (operations) => session.apply(operations, session.editor.version),
    revert: (id) => session.revert(id),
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

/** The ID of the change that the edits made, or the code of the error. */
async function write(host: Host, edits: unknown[], baseVersion = host.version()): Promise<string> {
  const outcome = await host.call("edit_deck", { baseVersion, title: "AI", edits });
  return outcome.ok ? (outcome.value as { changeId: string }).changeId : `error:${outcome.error.body.code}`;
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
const applied = (host: Host) => host.changes().map(({ parts }) => parts.map((part) => part.applied));

describe.each([
  ["an Editor in the same process", playground],
  ["a DocumentSession", vscode],
])("overlapping edits with %s", (_, make) => {
  /** A host whose agent read the document before the person edited it. */
  async function readThenEdited(edit: Operation[]): Promise<Host> {
    const host = make();
    await host.call("read_deck", {});
    await host.edit(edit);
    return host;
  }

  it.each([
    ["another slide", notes("B", "human"), 1],
    ["another value of the same slide", notes("A", "human"), 0],
  ])("keeps both the write and the person's edit of %s", async (_name, edit, slide) => {
    const host = await readThenEdited(edit);
    expect(await write(host, AI_TEXT, 0)).not.toContain("error");
    expect(text(host.deck())).toBe("AI");
    expect(slideNotes(host.deck(), slide)).toBe("human");
  });

  it("refuses the write when the person changed the same text after the read", async () => {
    const host = await readThenEdited(typing);
    expect(await write(host, AI_TEXT, 0)).toBe("error:edit-conflict");
    expect(text(host.deck())).toBe("human");
    expect(host.changes()).toEqual([]);
  });

  it("keeps the person's move of the element that a write rewrites", async () => {
    const host = await readThenEdited(moving);
    const refused = (await write(host, AI_TEXT, 0)).startsWith("error:");
    // Refusing the write is allowed, although the edits are independent. Losing the move is not.
    expect(body(host.deck()).frame.x).toBe(50000);
    expect(text(host.deck())).toBe(refused ? "orig" : "AI");
  });

  it("removes a write with one undo, and lists the change as taken back", async () => {
    const host = make();
    const before = host.deck();
    await write(host, [...AI_TEXT, ...notes("B", "agent")]);
    expect(applied(host)).toEqual([[true, true]]);
    await host.undo();
    expect(host.deck()).toEqual(before);
    expect(applied(host)).toEqual([[false, false]]);
  });

  it("takes a write back after the person edited beside it, as one undo step", async () => {
    const host = make();
    const id = await write(host, AI_TEXT);
    await host.edit(notes("B", "human"));
    expect(await host.revert(id)).toBe(true);
    expect(text(host.deck())).toBe("orig");
    expect(slideNotes(host.deck(), 1)).toBe("human");
    await host.undo();
    expect(text(host.deck())).toBe("AI");
    expect(applied(host)).toEqual([[true]]);
  });
});
