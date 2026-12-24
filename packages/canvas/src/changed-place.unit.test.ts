import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type Deck,
  Editor,
  type Operation,
  reorderElements,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";
import { changedPlace } from "./changed-place.ts";

const shape = (id: string, x = 0) => createShape(id, "rect", createFrame(x, 0, 1000000, 1000000));
const move = (elementId: string): Operation => ({
  type: "setElementProps",
  elementId,
  props: { frame: createFrame(0, 3000000, 1000000, 1000000) },
});
/** Slide s1 holds the shapes a and b with a connector between them, and a group. s2 holds c, and s3 nothing. */
function sample(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [shape("a"), shape("b", 4000000), createGroup("group", [shape("inner", 8000000)])]),
    createSlide("s2", [shape("c")]),
    createSlide("s3"),
  );
  const editor = new Editor(deck);
  editor.transact({ operations: addConnector(editor.deck, "line", "a", "b") });
  return editor.deck;
}
/** Where an undo of the operations shows, from the slide that is shown. */
function undone(shownId: string, operations: (deck: Deck) => Operation[], selected: string[] = []) {
  const editor = new Editor(sample());
  const result = editor.transact({ operations: operations(editor.deck) });
  expect(result.ok).toBe(true);
  const before = editor.deck;
  editor.undo();
  // A host can give a copy of the document, which shares no objects with the one before.
  const place = changedPlace(before, editor.deck, shownId, new Set(selected));
  expect(changedPlace(structuredClone(before), editor.deck, shownId, new Set(selected))).toEqual(place);
  return place;
}

describe("the place that shows a change", () => {
  it("is the shown slide when it changed, or else the first slide that did", () => {
    expect(undone("s2", () => [move("a"), move("c")])).toEqual({ slideId: "s2", elementIds: ["c"] });
    expect(undone("s3", () => [move("a"), move("c")])).toEqual({ slideId: "s1", elementIds: ["a"] });
  });

  it("names the elements that changed, came back or changed places, without the connector that followed one", () => {
    expect(undone("s1", () => [move("a")])).toEqual({ slideId: "s1", elementIds: ["a"] });
    expect(undone("s1", () => [move("inner")])).toEqual({ slideId: "s1", elementIds: ["group"] });
    expect(undone("s1", () => [{ type: "deleteElement", elementId: "b" }])).toEqual({ slideId: "s1", elementIds: ["b"] });
    expect(undone("s1", (deck) => reorderElements(deck, ["a"], "front"))).toEqual({ slideId: "s1", elementIds: ["a"] });
    expect(undone("s1", () => [{ type: "setElementProps", elementId: "line", props: { name: "Arrow" } }])).toEqual({
      slideId: "s1",
      elementIds: ["line"],
    });
    expect(undone("s1", () => [{ type: "setSlideProps", slideId: "s1", props: { hidden: true } }])).toEqual({
      slideId: "s1",
      elementIds: [],
    });
  });

  it("takes the selected one of two neighbors that swapped places, since either can be the one that moved", () => {
    const forward = (): Operation[] => [{ type: "moveElement", elementId: "a", slideId: "s1", parentId: null, index: 1 }];
    expect(undone("s1", forward, ["a"])).toEqual({ slideId: "s1", elementIds: ["a"] });
    expect(undone("s1", forward, ["line"])).toEqual({ slideId: "s1", elementIds: ["a", "b"] });
    const both = (): Operation[] => [move("b"), ...forward()];
    expect(undone("s1", both, ["a"])).toEqual({ slideId: "s1", elementIds: ["a", "b"] });
  });

  it("is a slide that came back or changed places, or the neighbor of one that is gone", () => {
    expect(undone("s1", () => [{ type: "deleteSlide", slideId: "s2" }])).toEqual({ slideId: "s2", elementIds: [] });
    expect(undone("s1", () => [{ type: "insertSlide", index: 2, slide: createSlide("new") }])).toEqual({ slideId: "s3" });
    expect(undone("s1", () => [{ type: "insertSlide", index: 3, slide: createSlide("new") }])).toEqual({ slideId: "s3" });
    expect(undone("s1", () => [{ type: "moveSlide", slideId: "s3", index: 0 }])).toEqual({ slideId: "s3" });
  });

  it("is nowhere for the notes, the theme and the settings of the document", () => {
    expect(undone("s1", () => [{ type: "setSlideProps", slideId: "s2", props: { notes: "Say this" } }])).toBeUndefined();
    expect(
      undone("s1", (deck) => [
        { type: "setDeckProps", props: { theme: { ...deck.theme, colors: { ...deck.theme.colors, accent1: "112233" } } } },
      ]),
    ).toBeUndefined();
    expect(undone("s1", () => [{ type: "setDeckProps", props: { pageNumbering: { enabled: true, start: 5 } } }])).toBeUndefined();
  });
});
