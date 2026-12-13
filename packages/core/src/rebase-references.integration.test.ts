// A stale proposal that would refer to something a concurrent edit took away, or take away something a concurrent edit
// started to use, is returned as a conflict instead of failing when it is applied.
import { describe, expect, it } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createShape,
  createSlide,
  type Deck,
  Editor,
  type Fill,
  type Operation,
} from "./index.ts";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));
const imageFill: Fill = { kind: "image", assetId: "img", crop: { left: 0, top: 0, right: 0, bottom: 0 } };

function withAsset(): Deck {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "memory:img", pixelWidth: 10, pixelHeight: 10 });
  deck.slides.push(createSlide("s", [shape("a")]));
  return deck;
}

function propose(editor: Editor, operations: Operation[]) {
  const proposal = editor.propose({ baseVersion: 0, operations });
  return { codes: proposal.conflicts.map((c) => c.code), errors: proposal.errors, proposal };
}

function commit(editor: Editor, operations: Operation[]) {
  expect(editor.transact({ operations }).ok).toBe(true);
}

describe("assets", () => {
  it.each<[string, Operation]>([
    [
      "an image",
      { type: "insertElement", slideId: "s", parentId: null, index: 1, element: createImage("i", "img", createFrame(0, 0, 100, 100)) },
    ],
    ["a shape fill", { type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ["a slide background", { type: "setSlideProps", slideId: "s", props: { background: imageFill } }],
  ])("conflicts when a proposal deletes an asset that a human started to use in %s", (_, use) => {
    const editor = new Editor(withAsset());
    commit(editor, [use]);
    const { codes, errors } = propose(editor, [{ type: "deleteAsset", assetId: "img" }]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["concurrent-edit"]);
  });

  it.each<[string, Operation]>([
    ["a shape fill", { type: "setElementProps", elementId: "a", props: { fill: imageFill } }],
    ["a slide background", { type: "setSlideProps", slideId: "s", props: { background: imageFill } }],
    ["a new slide", { type: "insertSlide", index: 1, slide: { ...createSlide("t"), background: imageFill } }],
  ])("conflicts when a proposal uses an asset in %s that a human deleted", (_, use) => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "deleteAsset", assetId: "img" }]);
    const { codes, errors } = propose(editor, [use]);
    expect(errors).toEqual([]);
    expect(codes).toEqual(["target-deleted"]);
  });

  it("deletes an asset that a human did not start to use", () => {
    const editor = new Editor(withAsset());
    commit(editor, [{ type: "setElementProps", elementId: "a", props: { name: "Box" } }]);
    const { proposal } = propose(editor, [{ type: "deleteAsset", assetId: "img" }]);
    expect(proposal.conflicts).toEqual([]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck.assets).toEqual([]);
  });
});

describe("groups", () => {
  function setup() {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s1", [createGroup("g", [shape("a"), createGroup("h", [shape("b"), shape("c")])]), shape("x")]));
    deck.slides.push(createSlide("s2"));
    return new Editor(deck);
  }
  const into = (parentId: string): Operation[][] => [
    [{ type: "insertElement", slideId: "s1", parentId, index: 0, element: shape("new") }],
    [{ type: "moveElement", elementId: "x", slideId: "s1", parentId, index: 0 }],
  ];

  it.each(["g", "h"])("conflicts when a proposal puts an element into group %s after a human moved g to another slide", (parentId) => {
    for (const operations of into(parentId)) {
      const editor = setup();
      commit(editor, [{ type: "moveElement", elementId: "g", slideId: "s2", parentId: null, index: 0 }]);
      const { codes, errors } = propose(editor, operations);
      expect(errors).toEqual([]);
      expect(codes).toEqual(["concurrent-edit"]);
    }
  });

  it("puts an element into a group after a human moved the group past other siblings", () => {
    for (const operations of into("h")) {
      const deck = setup().deck;
      const editor = new Editor({
        ...deck,
        slides: deck.slides.map((s) => (s.id === "s1" ? { ...s, elements: [...s.elements, shape("y")] } : s)),
      });
      commit(editor, [{ type: "moveElement", elementId: "g", slideId: "s1", parentId: null, index: 2 }]);
      const { proposal } = propose(editor, operations);
      expect(proposal.conflicts).toEqual([]);
      expect(editor.accept(proposal).ok).toBe(true);
    }
  });

  // Of two swapped siblings, values cannot say which one moved, so x may have moved.
  it("conflicts when a proposal moves an element out of a list where it swapped places with a sibling", () => {
    const editor = setup();
    commit(editor, [{ type: "moveElement", elementId: "g", slideId: "s1", parentId: null, index: 1 }]);
    expect(propose(editor, into("h")[1]!).codes).toEqual(["concurrent-edit"]);
    const other = setup();
    commit(other, [{ type: "moveElement", elementId: "g", slideId: "s1", parentId: null, index: 1 }]);
    const { proposal } = propose(other, into("h")[0]!);
    expect(proposal.conflicts).toEqual([]);
  });
});
