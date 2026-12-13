import { expect, it } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  Editor,
  type Operation,
  type OperationError,
  rebase,
} from "./index.ts";

const rename = (name: string): Operation => ({ type: "setElementProps", elementId: "a", props: { name } });
const description: Operation = { type: "setElementProps", elementId: "a", props: { description: "Human" } };

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "rect", createFrame(0, 0, 10000, 10000))]));
  return new Editor(deck);
}

it("accepts a convergent property while preserving unrelated human changes", () => {
  const editor = setup();
  const pending = editor.propose({
    baseVersion: 0,
    operations: [{ type: "setElementProps", elementId: "a", props: { name: "Same", role: "title" } }],
  });
  expect(editor.transact({ operations: [rename("Same"), description] }).ok).toBe(true);
  const before = editor.deck;
  expect(editor.accept(pending).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]).toMatchObject({ name: "Same", description: "Human", role: "title" });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toStrictEqual(before);
});

it("merges a rename after a human restored only that property", () => {
  const editor = setup();
  const before = editor.deck.slides[0]!.elements[0]!.name;
  const pending = editor.propose({ baseVersion: 0, operations: [rename("Proposed")] });
  for (const op of [rename("Temporary"), description, rename(before)]) expect(editor.transact({ operations: [op] }).ok).toBe(true);
  expect(editor.accept(pending).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]).toMatchObject({ name: "Proposed", description: "Human" });
});

it("does not let an edit written for a missing target act on a new element with that ID", () => {
  const editor = setup();
  expect(
    editor.transact({
      operations: [
        {
          type: "insertElement",
          element: createShape("new", "rect", createFrame(0, 0, 10000, 10000)),
          slideId: "s",
          parentId: null,
          index: 0,
        },
      ],
    }).ok,
  ).toBe(true);
  const pending = editor.propose({ baseVersion: 0, operations: [{ type: "deleteElement", elementId: "new" }] });
  expect(pending.errors).toMatchObject([{ code: "not-found", path: ["operations", 0] }]);
  expect(editor.accept(pending).ok).toBe(false);
});

it("throws when the concurrent operations are not the history of the document", () => {
  const editor = setup();
  const broken = { op: description, inverse: [{ type: "deleteElement" as const, elementId: "missing" }] };
  expect(() => rebase([rename("P")], [broken], editor.deck)).toThrow(
    expect.objectContaining({ name: "OperationError", code: "invalid-history" }) as OperationError,
  );
});

it.each<[string, Operation]>([
  ["overwrite", rename("Different")],
  ["deletion", { type: "deleteElement", elementId: "a" }],
])("does not mistake an intermediate matching value for a safe %s", (_, last) => {
  const editor = setup();
  const pending = editor.propose({ baseVersion: 0, operations: [rename("Human"), last] });
  expect(pending.preview).not.toBeNull();
  expect(editor.transact({ operations: [rename("Human")] }).ok).toBe(true);
  const before = editor.deck;
  expect(editor.accept(pending).ok).toBe(false);
  expect(editor.deck).toBe(before);
});

it("reports the indices of independent conflicting writes together", () => {
  const editor = setup();
  expect(editor.transact({ operations: [rename("Human"), description] }).ok).toBe(true);
  const pending = editor.propose({
    baseVersion: 0,
    operations: [rename("AI"), { type: "setElementProps", elementId: "a", props: { description: "AI" } }],
  });
  expect(pending.conflicts.map((c) => c.index)).toEqual([0, 1]);
});

function grouped() {
  const deck = createEmptyDeck();
  const children = ["a", "b"].map((id, i) => createShape(id, "rect", createFrame(i * 20000, 0, 10000, 10000)));
  deck.slides.push(createSlide("s", [createGroup("group", children)]), createSlide("next"));
  return new Editor(deck);
}
const moveOut: Operation = { type: "moveElement", elementId: "a", slideId: "next", parentId: null, index: 0 };

it("keeps a child moved out and edited before accepting a group deletion", () => {
  const editor = grouped();
  const pending = editor.propose({ baseVersion: 0, operations: [{ type: "deleteElement", elementId: "group" }] });
  expect(editor.transact({ operations: [moveOut, rename("Saved")] }).ok).toBe(true);
  const before = editor.deck;
  expect(editor.accept(pending).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements).toEqual([]);
  expect(editor.deck.slides[1]!.elements).toEqual(before.slides[1]!.elements);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toStrictEqual(before);
});

it("reports a conflict when two valid removals together empty the group", () => {
  const editor = grouped();
  const input = { baseVersion: 0, operations: [{ type: "deleteElement" as const, elementId: "b" }] };
  const pending = editor.propose(input);
  expect(pending.preview).not.toBeNull();
  expect(editor.transact({ operations: [moveOut] }).ok).toBe(true);
  const before = editor.deck;
  const current = editor.propose(input);
  expect(current.errors).toEqual([]);
  expect(current.conflicts).toMatchObject([{ code: "concurrent-edit", index: 0 }]);
  expect(editor.accept(pending).ok).toBe(false);
  expect(editor.deck).toBe(before);
});

it("allows a temporary empty group when a later operation removes it", () => {
  const editor = grouped();
  const pending = editor.propose({
    baseVersion: 0,
    operations: [
      { type: "deleteElement", elementId: "b" },
      { type: "deleteElement", elementId: "group" },
    ],
  });
  expect(editor.transact({ operations: [moveOut] }).ok).toBe(true);
  expect(editor.accept(pending).ok).toBe(true);
  expect(editor.deck.slides[1]!.elements[0]!.id).toBe("a");
});
