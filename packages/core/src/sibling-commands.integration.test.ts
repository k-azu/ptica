// Commands on the children of groups, which the canvas lets a person select without taking the group apart.
import { expect, it } from "vitest";
import {
  addConnector,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTable,
  type Deck,
  deleteElements,
  Editor,
  type GroupElement,
  groupElements,
  locateElement,
  type Operation,
  pasteElements,
  type SlideElement,
  slideSpace,
  stepElements,
  ungroupElements,
  validateDeck,
  visualBounds,
} from "./index.ts";

const rect = (id: string, ...at: [number, number, number, number]) => createShape(id, "rect", createFrame(...at));
const deckOf = (...elements: SlideElement[]): Deck => ({ ...createEmptyDeck(), slides: [createSlide("s", elements)] });
const childIds = (deck: Deck, id: string) => (locateElement(deck, id)!.element as GroupElement).children.map((child) => child.id);
const slideIds = (deck: Deck) => deck.slides[0]!.elements.map((element) => element.id);
/** The boxes of elements as they look on the slide, rounded, since a turned group rounds its children to whole EMU. */
const boxes = (deck: Deck, ids: string[]) =>
  ids.map((id) => {
    const { x, y, cx, cy } = visualBounds(locateElement(slideSpace(deck, [id]).deck, id)!.element);
    return [x, y, cx, cy].map(Math.round);
  });
function applied(deck: Deck, operations: Operation[]): Deck {
  const editor = new Editor(deck),
    before = editor.deck;
  const result = editor.transact({ operations });
  expect(result.ok ? [] : result.errors).toEqual([]);
  const after = editor.deck;
  expect(validateDeck(after)).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(before);
  return after;
}
const turned = (group: GroupElement, rot: number): GroupElement => ({ ...group, frame: { ...group.frame, rot } });

it("groups children inside their group and takes the inner group apart again, without moving them", () => {
  const deck = deckOf(turned(createGroup("g", [rect("a", 0, 0, 10, 10), rect("b", 20, 0, 10, 10), rect("c", 40, 0, 10, 30)]), 5400000));
  const grouped = applied(deck, groupElements(deck, ["a", "b"], "inner"));
  expect([childIds(grouped, "g"), childIds(grouped, "inner")]).toEqual([
    ["inner", "c"],
    ["a", "b"],
  ]);
  expect(boxes(grouped, ["a", "b", "c"])).toEqual(boxes(deck, ["a", "b", "c"]));
  const apart = applied(grouped, ungroupElements(grouped, ["inner"]));
  expect(childIds(apart, "g")).toEqual(["a", "b", "c"]);
  expect(boxes(apart, ["a", "b", "c"])).toEqual(boxes(deck, ["a", "b", "c"]));
  // All children of a group can form a group in it too.
  const all = applied(deck, groupElements(deck, ["a", "b", "c"], "inner"));
  expect(childIds(all, "g")).toEqual(["inner"]);
  expect(() => groupElements(grouped, ["a", "c"], "x")).toThrow(expect.objectContaining({ code: "invalid-target" }));
});

it("connects two shapes of the same group inside the group", () => {
  const deck = deckOf(createGroup("g", [rect("a", 0, 0, 1000, 1000), rect("b", 5000, 0, 1000, 1000)]), rect("out", 9000, 0, 1000, 1000));
  const connected = applied(deck, addConnector(deck, "line", "a", "b"));
  expect(childIds(connected, "g")).toEqual(["a", "b", "line"]);
  expect(locateElement(connected, "line")!.element.frame).toMatchObject({ x: 1000, cx: 4000 });
  expect(() => addConnector(deck, "line", "a", "out")).toThrow(expect.objectContaining({ code: "invalid-target" }));
});

it("deletes children, and the groups that lose all of them", () => {
  const inner = createGroup("inner", [rect("a", 0, 0, 10, 10), rect("b", 20, 0, 10, 10)]);
  const deck = deckOf(createGroup("g", [inner, rect("c", 40, 0, 10, 10)]), rect("d", 0, 90, 10, 10));
  expect(childIds(applied(deck, deleteElements(deck, ["a"])), "inner")).toEqual(["b"]);
  expect(childIds(applied(deck, deleteElements(deck, ["a", "b"])), "g")).toEqual(["c"]);
  expect(slideIds(applied(deck, deleteElements(deck, ["a", "b", "c"])))).toEqual(["d"]);
  // A child of a deleted group goes with it, once.
  expect(deleteElements(deck, ["g", "a"])).toEqual([{ type: "deleteElement", elementId: "g" }]);
});

it("moves elements one step in front of or behind what is beside them", () => {
  const four = ["a", "b", "c", "d"].map((id, i) => rect(id, i * 20, 0, 10, 10));
  for (const inGroup of [false, true]) {
    const deck = inGroup ? deckOf(createGroup("g", four)) : deckOf(...four);
    const order = (ids: string[], direction: "forward" | "backward") => {
      const next = applied(deck, stepElements(deck, ids, direction));
      return (inGroup ? childIds(next, "g") : slideIds(next)).join("");
    };
    expect([order(["a", "b"], "forward"), order(["c", "d"], "backward"), order(["a", "c"], "forward")]).toEqual(["cabd", "acdb", "badc"]);
    expect(stepElements(deck, ["c", "d"], "forward")).toEqual([]);
  }
});

it("copies children of a turned group to a slide where they are, with tables upright", () => {
  const table = createTable("t", createFrame(400, 0, 200, 100), 1, 1);
  const deck = deckOf(turned(createGroup("g", [rect("a", 0, 0, 100, 300), table]), 5400000));
  const { operations } = pasteElements(deck, "s", deck, ["a", "t"], 0, 0);
  const pasted = applied(deck, operations);
  const [, a, t] = pasted.slides[0]!.elements;
  expect(boxes(pasted, [a!.id])).toEqual(boxes(deck, ["a"]));
  expect(t!.frame).toMatchObject({ rot: 0, cx: 200, cy: 100 });
});
