import { createDeck, createFrame, createShape, createSlide, type Deck } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import {
  type CanvasModel,
  enterMode,
  exitMode,
  initialModel,
  normalize,
  selectElements,
  selectSlide,
  setBrush,
  stepOut,
} from "./canvas-state.ts";

function sample(): Deck {
  const deck = createDeck();
  const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000000, 1000000));
  deck.slides.push(createSlide("A", [shape("a1"), shape("a2")]), createSlide("B", [shape("b1")]));
  return deck;
}
const settle = (model: CanvasModel, deck: Deck) => normalize(model, { shown: deck, document: deck });
const place = (model: CanvasModel, deck: Deck, tool = "text") => settle(enterMode(model, deck, { kind: "place", tool }), deck);

it("selects nothing while a new thing is placed, and gives the selection back when the person gives it up", () => {
  const deck = sample();
  const selected = selectElements(initialModel(deck), deck, ["a1", "a2"]);
  const placing = place(selected, deck);
  expect([placing.mode.kind, placing.elements.ids]).toEqual(["place", []]);
  expect(settle(stepOut(placing, deck), deck)).toMatchObject({ mode: { kind: "select" }, elements: { ids: ["a1", "a2"] } });
});

it("remembers the selection of before the first tool when the person goes from one tool to another", () => {
  const deck = sample();
  const first = place(selectElements(initialModel(deck), deck, ["a1"]), deck);
  const second = place(first, deck, "line");
  expect([second.mode, second.sessions > first.sessions]).toEqual([expect.objectContaining({ kind: "place", tool: "line" }), true]);
  expect(exitMode(second).elements.ids).toEqual(["a1"]);
});

it("does not give back what is gone", () => {
  const deck = sample();
  const placing = place(selectElements(initialModel(deck), deck, ["a1", "a2"]), deck);
  const changed: Deck = { ...deck, slides: deck.slides.map((slide) => ({ ...slide, elements: slide.elements.slice(1) })) };
  expect(settle(exitMode(settle(placing, changed)), changed).elements.ids).toEqual(["a2"]);
});

it("goes on with the thing on another slide, where the old selection does not come back", () => {
  const deck = sample();
  const placing = place(selectElements(initialModel(deck), deck, ["a1"]), deck);
  const there = settle(selectSlide(placing, deck, 1), deck);
  expect([there.slideId, there.mode.kind]).toEqual(["B", "place"]);
  expect(settle(exitMode(there), deck).elements.ids).toEqual([]);
});

it("ends when something is selected, the format brush starts or no slide is left", () => {
  const deck = sample();
  const placing = place(initialModel(deck), deck);
  expect(selectElements(placing, deck, ["a2"])).toMatchObject({ mode: { kind: "select" }, elements: { ids: ["a2"] } });
  expect(setBrush(placing, "once").mode.kind).toBe("select");
  expect(settle(placing, { ...deck, slides: [] }).mode.kind).toBe("select");
});
