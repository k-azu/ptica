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
  edit(operations: Operation[]): Promise<void>;
  /** The person takes a change back. */
  revert(id: string): Promise<boolean>;
  undo(): Promise<void>;
  redo(): Promise<void>;
}

function playground(deck = sample()): Host {
  const editor = sdk.createEditor(sdk.storeDocument(deck, { validate: false }));
  const tools = createDeckTools(editor);
  return {
    call: (name, input) => tools.runAsync(name, input, {}),
    changes: () => tools.changes.list(),
    deck: () => editor.deck,
    async edit(operations) {
      const result = editor.transact({ origin: "user", operations });
      if (!result.ok) throw new Error(result.errors.map((e) => e.message).join(" / "));
    },
    revert: async (id) => tools.changes.revert(id),
    async undo() {
      editor.undo();
    },
    async redo() {
      editor.redo();
    },
  };
}

function vscode(deck = sample()): Host {
  const versions: Deck[] = [deck];
  let at = 0;
  const session = new DocumentSession(sdk, deck, async (next) => {
    versions.splice(++at, Infinity, next);
    return true;
  });
  return {
    call: (name, input) => session.run(name, input),
    changes: () => session.changes.list(),
    deck: () => session.editor.deck,
    edit: async (operations) => {
      await session.apply(operations, session.editor.version);
    },
    revert: (id) => session.revert(id),
    async undo() {
      if (at > 0) session.ingest(versions[--at]!);
    },
    async redo() {
      if (at < versions.length - 1) session.ingest(versions[++at]!);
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

/** The agent reads the whole document, as it does before it edits what the person may have changed. Returns the version. */
async function read(host: Host): Promise<number> {
  for (const { id } of host.deck().slides) await host.call("read_deck", { slideId: id });
  return ((await host.call("read_deck", {})) as { value: { version: number } }).value.version;
}
/** The ID of the change that the edits made, or the code of the error. Without a version, the agent reads the document first. */
async function write(host: Host, edits: unknown[], baseVersion?: number, changeId?: string): Promise<string> {
  const version = baseVersion ?? (await read(host));
  const outcome = await host.call("edit_deck", { baseVersion: version, title: "AI", edits, ...(changeId ? { changeId } : {}) });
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
/** What the list says about each part of each change. */
const states = (host: Host) =>
  host.changes().map(({ parts }) => parts.map((part) => (part.editedSince ? "edited" : part.applied ? "applied" : "taken back")).join());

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

  it("brings a change back with its warning when the take-back is undone, and takes it back again with redo", async () => {
    const host = make();
    const id = await write(host, AI_TEXT);
    await host.edit(typing.map((op) => ({ ...op, to: 2 }) as Operation));
    expect(states(host)).toEqual(["edited"]);
    await host.revert(id);
    expect([text(host.deck()), ...states(host)]).toEqual(["orig", "taken back"]);
    await host.undo();
    expect([text(host.deck()), ...states(host)]).toEqual(["human", "edited"]);
    await host.redo();
    expect([text(host.deck()), ...states(host)]).toEqual(["orig", "taken back"]);
    await host.undo();
    expect(await host.revert(id)).toBe(true);
    expect(text(host.deck())).toBe("orig");
  });

  it.each([
    ["took back", (host: Host, id: string) => host.revert(id)],
    ["undid", (host: Host) => host.undo()],
  ])("lists a further write of a change that the person %s, and takes back only that write", async (_name, back) => {
    const host = make();
    const id = await write(host, AI_TEXT);
    await back(host, id);
    await host.edit(typing);
    expect(states(host)).toEqual(["taken back"]);
    expect(await write(host, [{ type: "setPlainText", elementId: "body", text: "human, by AI" }], undefined, id)).toBe(id);
    expect(states(host)).toEqual(["applied"]);
    expect(await host.revert(id)).toBe(true);
    expect([text(host.deck()), ...states(host)]).toEqual(["human", "taken back"]);
  });

  it("does not warn of the change's own second write, nor of an edit beside it", async () => {
    const host = make();
    const id = await write(host, AI_TEXT);
    await host.edit(notes("B", "human"));
    await write(host, [{ type: "setPlainText", elementId: "body", text: "AI 2" }], undefined, id);
    expect(states(host)).toEqual(["applied"]);
    await host.edit(notes("B", "human again"));
    expect(states(host)).toEqual(["applied"]);
    await host.revert(id);
    expect([text(host.deck()), slideNotes(host.deck(), 1)]).toEqual(["orig", "human again"]);
  });

  it.each([1, 2, 3, 4, 5, 6])("says the same of every change each time undo and redo return to a document (seed %i)", async (seed) => {
    let state = seed;
    const rand = (n: number) => {
      state = (state * 1664525 + 1013904223) >>> 0;
      return Math.floor((state / 2 ** 32) * n);
    };
    const empty = createEmptyDeck();
    empty.slides = ["A", "B", "C"].map((id) =>
      createSlide(id, [createTextBox(`${id}t`, createFrame(0, 0, 100000, 100000), createTextBody([createParagraph([createTextRun(id)])]))]),
    );
    const host = make(empty);
    /** What the list said at each step of the undo history. A change made after a step is not in the document there. */
    const history = [new Map<string, string>()];
    let at = 0;
    const said = () => new Map(host.changes().map(({ id, parts }) => [id, JSON.stringify(parts)]));
    const own: string[] = [];
    const randomEdit = (by: string): Operation[] => {
      const slides = host.deck().slides;
      const slide = slides[rand(slides.length)]!;
      const kind = rand(5);
      if (kind === 0) return [{ type: "insertSlide", index: rand(slides.length + 1), slide: createSlide(`${by}${rand(1e9)}`) }];
      if (kind === 1 && slides.length > 1) return [{ type: "deleteSlide", slideId: slide.id }];
      if (kind === 2) return notes(slide.id, `${by}${rand(1e9)}`);
      const element = slide.elements[0];
      if (!element) return notes(slide.id, `${by}${rand(1e9)}`);
      const body = createTextBody([createParagraph([createTextRun(`${by}${rand(1e9)}`)])]);
      return [{ type: "setElementProps", elementId: element.id, props: { text: body } }];
    };
    for (let step = 0; step < 60; step++) {
      const before = host.deck();
      const kind = rand(8);
      if (kind < 2 && at > 0) {
        await host.undo();
        at--;
      } else if (kind === 2 && at < history.length - 1) {
        await host.redo();
        at++;
      } else {
        if (kind === 3 && own.length) await host.revert(own[rand(own.length)]!);
        // Each write makes a change of its own, since a further write says more about the change at every step.
        else if (kind < 6) own.push(await write(host, randomEdit("ai")));
        else await host.edit(randomEdit("me"));
        if (host.deck() === before) continue;
        history.splice(++at, Infinity, said());
      }
      const now = said();
      for (const [id, parts] of history[at]!) expect(now.get(id), `step ${step}`).toBe(parts);
      for (const { id, parts } of host.changes())
        if (!history[at]!.has(id))
          expect(
            parts.filter((part) => part.applied),
            `step ${step}`,
          ).toEqual([]);
    }
    expect(own.length).toBeGreaterThan(5);
  });
});
