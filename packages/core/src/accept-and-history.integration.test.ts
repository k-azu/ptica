// What accepting a proposal and replaying history promise. A proposal is prepared once: accepting it at the version it
// was prepared at commits the previewed document, and undo and redo return to documents that the editor already
// accepted, so the policies that checked each step are not applied again to the flattened history entry.

import {
  createDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type Deck,
  Editor,
  type EditorOptions,
  ExtensionRegistry,
  type GroupElement,
  type Operation,
} from "@ptica/core/app-api";
import { describe, expect, it } from "vitest";

const groups = ["test:a", "test:b"].map((id) => ({ id, version: 1, validate: () => [] }));
const binding = (extension: string) => ({ extension, dataVersion: 1, data: {}, elements: { item: "child" } });
const bindingOf = (deck: Deck) => (deck.slides[0]!.elements[0] as GroupElement).binding?.extension;

function boundDeck(): Deck {
  const deck = createDeck();
  const group = { ...createGroup("g", [createShape("child", "rect", createFrame(0, 0, 1000, 1000))]), binding: binding("test:a") };
  deck.slides.push(createSlide("s", [group, createShape("a", "rect", createFrame(0, 2000, 1000, 1000))]));
  return deck;
}
const unbind: Operation = { type: "setElementProps", elementId: "g", props: { binding: null } };
const bindTo = (extension: string): Operation => ({ type: "setElementProps", elementId: "g", props: { binding: binding(extension) } });
const rename = (elementId: string, name: string): Operation => ({ type: "setElementProps", elementId, props: { name } });

describe("Undo and redo return to documents the editor accepted", () => {
  it("undoes and redoes, in one step, merged edits that remove one group binding and attach another", () => {
    const editor = new Editor(boundDeck(), { extensions: new ExtensionRegistry({ groups }) });
    const before = editor.deck;
    expect(editor.transact({ operations: [unbind], mergeKey: "binding" }).ok).toBe(true);
    expect(editor.transact({ operations: [bindTo("test:b")], mergeKey: "binding" }).ok).toBe(true);
    const after = editor.deck;

    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.canUndo).toBe(false);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  });

  it("still rejects switching a group binding to another extension in one edit", () => {
    const editor = new Editor(boundDeck(), { extensions: new ExtensionRegistry({ groups }) });
    const result = editor.transact({ operations: [bindTo("test:b")] });
    expect(result).toMatchObject({ ok: false, errors: [{ code: "extension-readonly" }] });
    expect(editor.version).toBe(0);
  });
});

describe("Accepting a proposal at its own version commits its preview", () => {
  it("commits a proposal whose derive hook attaches a binding, as the preview showed", () => {
    const hooks = [
      {
        id: "test:rebind",
        deriveOperations: (deck: Deck) => (bindingOf(deck) ? [] : [bindTo("test:b")]),
      },
    ];
    const editor = new Editor(boundDeck(), { extensions: new ExtensionRegistry({ groups, hooks }) });
    const proposal = editor.propose({ baseVersion: 0, operations: [unbind] });
    expect(proposal.preview && bindingOf(proposal.preview)).toBe("test:b");

    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck).toBe(proposal.preview);
    expect(editor.undo()?.ok).toBe(true);
    expect(bindingOf(editor.deck)).toBe("test:a");
  });

  it("runs derive hooks when it prepares a proposal, not again when it accepts it", () => {
    let calls = 0;
    const deriveOperations: EditorOptions["deriveOperations"] = () => {
      calls++;
      return [];
    };
    const editor = new Editor(boundDeck(), { deriveOperations });
    const proposal = editor.propose({ baseVersion: 0, operations: [rename("a", "Proposed")] });
    expect(calls).toBe(1);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(calls).toBe(1);
  });

  it("checks the transaction policy again at approval, and a rejection changes nothing", () => {
    let blocked = false;
    const checkTransaction: EditorOptions["checkTransaction"] = (check) =>
      blocked && check.kind === "transact" ? [{ severity: "error", code: "test-blocked", message: "Blocked.", path: [] }] : [];
    const editor = new Editor(boundDeck(), { checkTransaction });
    const before = editor.deck;
    const proposal = editor.propose({ baseVersion: 0, operations: [rename("a", "Proposed")] });
    expect(proposal.errors).toEqual([]);

    blocked = true;
    expect(editor.accept(proposal)).toMatchObject({ ok: false, errors: [{ code: "test-blocked" }] });
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(0);
    expect(editor.canUndo).toBe(false);

    blocked = false;
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck).toBe(proposal.preview);
  });

  it("prepares a proposal of another editor again, with its own rules, even at the same version", () => {
    const derived: EditorOptions["deriveOperations"] = (deck) =>
      deck.slides[0]!.elements[1]!.name === "Proposed" ? [rename("g", "Derived elsewhere")] : [];
    const author = new Editor(boundDeck(), { deriveOperations: derived });
    const receiver = new Editor(boundDeck());
    const proposal = author.propose({ baseVersion: 0, operations: [rename("a", "Proposed")] });
    expect(proposal.preview?.slides[0]?.elements[0]?.name).toBe("Derived elsewhere");

    expect(receiver.accept(proposal).ok).toBe(true);
    expect(receiver.deck.slides[0]!.elements.map((el) => el.name)).toEqual([boundDeck().slides[0]!.elements[0]!.name, "Proposed"]);
  });
});
