// The parts of an edit that stand on their own, and what is left of it with some of them.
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
  setHeaderFooter,
  setPageNumbering,
} from "@ptica/core/engine";
import { expect, it } from "vitest";
import { changeUnits, unitsBetween } from "./change-units.ts";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));

function setup(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [shape("a")]), createSlide("s2", [shape("b")]));
  return deck;
}

const apply = (deck: Deck, operations: readonly Operation[]): Deck => operations.reduce((d, op) => applyOperation(d, op).deck, deck);
const keys = (deck: Deck, operations: Operation[]) => changeUnits(deck, operations).map((unit) => unit.key);

const notes = (slideId: string, text: string): Operation => ({ type: "setSlideProps", slideId, props: { notes: text } });

it("puts the operations that change one slide in that slide's unit", () => {
  const deck = setup();
  const operations: Operation[] = [notes("s1", "one"), { type: "setElementProps", elementId: "a", props: { name: "A" } }];
  expect(changeUnits(deck, operations)).toEqual([{ key: "slide:s1", members: ["slide:s1"], operations: [0, 1] }]);
});

it("keeps two slides apart and lists them in the order of the deck", () => {
  const deck = setup();
  expect(changeUnits(deck, [notes("s2", "two"), notes("s1", "one")])).toEqual([
    { key: "slide:s1", members: ["slide:s1"], operations: [1] },
    { key: "slide:s2", members: ["slide:s2"], operations: [0] },
  ]);
});

it("ties the order of the slides to the slide that moved", () => {
  const deck = setup();
  deck.slides.push(createSlide("s3"));
  expect(changeUnits(deck, [{ type: "moveSlide", slideId: "s3", index: 0 }])).toEqual([
    { key: "slide:s3+order", members: ["slide:s3", "order"], operations: [0] },
  ]);
});

it("puts a change of the theme in the deck's unit", () => {
  const deck = setup();
  const theme: Operation = { type: "setDeckProps", props: { theme: { ...deck.theme, name: "Other" } } };
  expect(changeUnits(deck, [theme])).toEqual([{ key: "deck", members: ["deck"], operations: [0] }]);
});

it("merges the two slides of an element moved between them", () => {
  const deck = setup();
  const move: Operation = { type: "moveElement", elementId: "a", slideId: "s2", parentId: null, index: 0 };
  expect(changeUnits(deck, [move])).toEqual([{ key: "slide:s1+slide:s2", members: ["slide:s1", "slide:s2"], operations: [0] }]);
});

it("merges a new slide with the deck when it uses a layout that the same operations add", () => {
  const deck = apply(setup(), addStandardMaster(createEmptyDeck(), "m", "Master"));
  const layout = createMasterLayout(deck, "m", "m.new", "New");
  const slide: Operation = {
    type: "insertSlide",
    index: 2,
    slide: { ...createSlide("s3"), masterLayoutId: "m.new" },
  };
  const units = changeUnits(deck, [...layout, slide]);
  expect(units).toEqual([{ key: "slide:s3+deck", members: ["slide:s3", "deck"], operations: [...layout.map((_, i) => i), layout.length] }]);
});

it("joins a new image asset to the slide that shows it, without a unit for the deck", () => {
  const deck = setup();
  const asset: ImageAsset = { id: "img", kind: "image", mimeType: "image/png", uri: "asset:img", pixelWidth: 4, pixelHeight: 4 };
  const operations: Operation[] = [
    { type: "insertAsset", index: 0, asset },
    { type: "insertElement", slideId: "s1", parentId: null, index: 1, element: createImage("pic", "img", createFrame(0, 0, 100, 100)) },
  ];
  expect(changeUnits(deck, operations)).toEqual([{ key: "slide:s1", members: ["slide:s1"], operations: [0, 1] }]);
});

/** Three plain slides. */
function threeSlides(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  return deck;
}

it("keeps page number slots with the setting that shows them", () => {
  const deck = threeSlides();
  const operations = setPageNumbering(deck, { enabled: true });
  expect(operations.length).toBe(4);
  expect(keys(deck, operations)).toEqual(["slide:s1+slide:s2+slide:s3+deck"]);
});

it("keeps footer slots with the setting that shows them", () => {
  const deck = threeSlides();
  const operations = setHeaderFooter(deck, { footer: { enabled: true, text: "Footer" }, date: { enabled: false, mode: "auto", text: "" } });
  expect(operations.length).toBe(4);
  expect(keys(deck, operations)).toEqual(["slide:s1+slide:s2+slide:s3+deck"]);
});

it("lists the units in which two documents differ without operations between them", () => {
  const before = setup();
  before.slides.push(createSlide("s3"));
  const between = (after: Deck) => unitsBetween(before, after).map((unit) => unit.key);
  expect(between(before)).toEqual([]);
  expect(between(structuredClone(before))).toEqual([]);
  expect(between(apply(before, [notes("s2", "two"), { type: "setElementProps", elementId: "a", props: { name: "A" } }]))).toEqual([
    "slide:s1",
    "slide:s2",
  ]);
  expect(between(apply(before, [{ type: "deleteSlide", slideId: "s1" }]))).toContain("slide:s1");
  expect(between(apply(before, [{ type: "moveSlide", slideId: "s3", index: 0 }]))).toContain("order");
  const theme: Operation = { type: "setDeckProps", props: { theme: { ...before.theme, name: "Other" } } };
  expect(between(apply(before, [theme]))).toEqual(["deck"]);
  // An image belongs to the slide that shows it.
  const asset: ImageAsset = { id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 };
  const image = createImage("img", "photo", createFrame(0, 0, 100, 100));
  const added = apply(before, [
    { type: "insertAsset", index: 0, asset },
    { type: "insertElement", slideId: "s2", parentId: null, index: 1, element: image },
  ]);
  expect(between(added)).toEqual(["slide:s2"]);
});
