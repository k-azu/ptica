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
  proposalUnits,
  setHeaderFooter,
  setPageNumbering,
} from "@ptica/core/engine";
import { expect, it } from "vitest";
import { selectOperations } from "./proposal-units.ts";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));

function setup(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [shape("a")]), createSlide("s2", [shape("b")]));
  return deck;
}

const apply = (deck: Deck, operations: readonly Operation[]): Deck => operations.reduce((d, op) => applyOperation(d, op).deck, deck);
const keys = (deck: Deck, operations: Operation[]) => proposalUnits(deck, operations).map((unit) => unit.key);

/** The operations of the units with the given keys. */
function select(deck: Deck, operations: Operation[], chosen: readonly string[]) {
  const picked = new Set(proposalUnits(deck, operations).flatMap((unit) => (chosen.includes(unit.key) ? unit.operations : [])));
  return selectOperations(deck, operations, (i) => picked.has(i));
}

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
  const chosen = select(deck, operations, ["slide:s2"]);
  expect(chosen).toEqual({ ok: true, operations: [operations[1]] });
  const after = apply(deck, chosen.ok ? chosen.operations : []);
  expect(after.slides.map((slide) => slide.notes ?? "")).toEqual(["", "two"]);
});

it("keeps every unit when all the keys are chosen and none when none is", () => {
  const deck = setup();
  const operations: Operation[] = [notes("s1", "one"), notes("s2", "two")];
  expect(select(deck, operations, keys(deck, operations))).toEqual({ ok: true, operations });
  expect(select(deck, operations, [])).toEqual({ ok: true, operations: [] });
});

/** Three plain slides, to watch where chosen slides land. */
function threeSlides(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"), createSlide("s3"));
  return deck;
}

const order = (deck: Deck, operations: Operation[], chosen: string[]) => {
  const selected = select(deck, operations, chosen);
  if (!selected.ok) throw new Error(selected.message);
  return apply(deck, selected.operations).slides.map((slide) => slide.id);
};

it("puts a chosen new slide where the whole proposal showed it, without the new slide before it", () => {
  const deck = threeSlides();
  const operations: Operation[] = [
    { type: "insertSlide", index: 1, slide: createSlide("n1") },
    { type: "insertSlide", index: 2, slide: createSlide("n2") },
  ];
  expect(apply(deck, operations).slides.map((slide) => slide.id)).toEqual(["s1", "n1", "n2", "s2", "s3"]);
  expect(order(deck, operations, ["slide:n2"])).toEqual(["s1", "n2", "s2", "s3"]);
});

it("moves a slide among the slides it was shown between when the new slide beside it is declined", () => {
  const deck = threeSlides();
  const operations: Operation[] = [
    { type: "insertSlide", index: 0, slide: createSlide("n1") },
    { type: "moveSlide", slideId: "s3", index: 1 },
  ];
  expect(apply(deck, operations).slides.map((slide) => slide.id)).toEqual(["n1", "s3", "s1", "s2"]);
  const moved = proposalUnits(deck, operations).find((unit) => unit.members.includes("order"))!;
  expect(order(deck, operations, [moved.key])).toEqual(["s3", "s1", "s2"]);
});

it("refuses a chosen slide whose place depends on a move the person declined", () => {
  const deck = threeSlides();
  const operations: Operation[] = [
    { type: "moveSlide", slideId: "s3", index: 0 },
    { type: "insertSlide", index: 1, slide: createSlide("n1") },
  ];
  expect(select(deck, operations, ["slide:n1"])).toMatchObject({ ok: false });
});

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
