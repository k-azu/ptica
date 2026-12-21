// The parts of a proposal that a person can accept on their own.
import {
  addStandardMaster,
  applyOperation,
  createEmptyDeck,
  createFrame,
  createImage,
  createMasterLayout,
  createShape,
  createSlide,
  type Deck,
  type ImageAsset,
  type Operation,
  proposalUnits,
  selectUnitOperations,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));

function setup(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [shape("a")]), createSlide("s2", [shape("b")]));
  return deck;
}

const apply = (deck: Deck, operations: readonly Operation[]): Deck => operations.reduce((d, op) => applyOperation(d, op).deck, deck);
const keys = (deck: Deck, operations: Operation[]) => proposalUnits(deck, operations).map((unit) => unit.key);

const notes = (slideId: string, text: string): Operation => ({ type: "setSlideProps", slideId, props: { notes: text } });

it("puts the operations that change one slide in that slide's unit", () => {
  const deck = setup();
  const operations: Operation[] = [notes("s1", "one"), { type: "setElementProps", elementId: "a", props: { name: "A" } }];
  expect(proposalUnits(deck, operations)).toEqual([{ key: "slide:s1", members: ["slide:s1"], operations: [0, 1] }]);
});

it("keeps two slides apart and lists them in the order of the deck", () => {
  const deck = setup();
  expect(proposalUnits(deck, [notes("s2", "two"), notes("s1", "one")])).toEqual([
    { key: "slide:s1", members: ["slide:s1"], operations: [1] },
    { key: "slide:s2", members: ["slide:s2"], operations: [0] },
  ]);
});

it("ties the order of the slides to the slide that moved", () => {
  const deck = setup();
  deck.slides.push(createSlide("s3"));
  expect(proposalUnits(deck, [{ type: "moveSlide", slideId: "s3", index: 0 }])).toEqual([
    { key: "slide:s3+order", members: ["slide:s3", "order"], operations: [0] },
  ]);
});

it("puts a change of the theme in the deck's unit", () => {
  const deck = setup();
  const theme: Operation = { type: "setDeckProps", props: { theme: { ...deck.theme, name: "Other" } } };
  expect(proposalUnits(deck, [theme])).toEqual([{ key: "deck", members: ["deck"], operations: [0] }]);
});

it("merges the two slides of an element moved between them", () => {
  const deck = setup();
  const move: Operation = { type: "moveElement", elementId: "a", slideId: "s2", parentId: null, index: 0 };
  expect(proposalUnits(deck, [move])).toEqual([{ key: "slide:s1+slide:s2", members: ["slide:s1", "slide:s2"], operations: [0] }]);
});

it("merges a new slide with the deck when it uses a layout the proposal adds", () => {
  const deck = apply(setup(), addStandardMaster(createEmptyDeck(), "m", "Master"));
  const layout = createMasterLayout(deck, "m", "m.new", "New");
  const slide: Operation = {
    type: "insertSlide",
    index: 2,
    slide: { ...createSlide("s3"), masterLayoutId: "m.new" },
  };
  const units = proposalUnits(deck, [...layout, slide]);
  expect(units).toEqual([{ key: "slide:s3+deck", members: ["slide:s3", "deck"], operations: [...layout.map((_, i) => i), layout.length] }]);
});

it("joins a new image asset to the slide that shows it, without a unit for the deck", () => {
  const deck = setup();
  const asset: ImageAsset = { id: "img", kind: "image", mimeType: "image/png", uri: "asset:img", pixelWidth: 4, pixelHeight: 4 };
  const operations: Operation[] = [
    { type: "insertAsset", index: 0, asset },
    { type: "insertElement", slideId: "s1", parentId: null, index: 1, element: createImage("pic", "img", createFrame(0, 0, 100, 100)) },
  ];
  expect(proposalUnits(deck, operations)).toEqual([{ key: "slide:s1", members: ["slide:s1"], operations: [0, 1] }]);
});

it("applies the operations of one chosen unit and leaves the other slide alone", () => {
  const deck = setup();
  const operations: Operation[] = [notes("s1", "one"), notes("s2", "two")];
  const units = proposalUnits(deck, operations);
  const chosen = selectUnitOperations(units, ["slide:s2"], operations);
  expect(chosen).toEqual([operations[1]]);
  const after = apply(deck, chosen);
  expect(after.slides.map((slide) => slide.notes ?? "")).toEqual(["", "two"]);
});

it("keeps every unit when all the keys are chosen and none when none is", () => {
  const deck = setup();
  const operations: Operation[] = [notes("s1", "one"), notes("s2", "two")];
  const units = proposalUnits(deck, operations);
  expect(selectUnitOperations(units, keys(deck, operations), operations)).toEqual(operations);
  expect(selectUnitOperations(units, [], operations)).toEqual([]);
});
