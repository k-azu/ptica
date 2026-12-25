import { expect, it } from "vitest";
import {
  align,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  distribute,
  Editor,
  locateElement,
  moveBy,
  type Operation,
  resizeGroup,
  resizeSelection,
  resizeShape,
  rotateSelection,
  type SlideElement,
  selectionFrame,
  slideSpace,
  validateDeck,
  visualBounds,
} from "./index.ts";

const rect = (id: string, ...at: [number, number, number, number]) => createShape(id, "rect", createFrame(...at));
const deckOf = (...elements: SlideElement[]): Deck => ({ ...createEmptyDeck(), slides: [createSlide("s", elements)] });
const frameOf = (deck: Deck, id: string) => locateElement(deck, id)!.element.frame;
/** The box of an element as it looks on the slide, also inside groups. */
const box = (deck: Deck, id: string) => visualBounds(locateElement(slideSpace(deck, [id]).deck, id)!.element);
function applied(deck: Deck, operations: Operation[]): Deck {
  const editor = new Editor(deck),
    before = editor.deck;
  expect(editor.transact({ operations }).ok).toBe(true);
  const after = editor.deck;
  expect(validateDeck(after)).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(before);
  return after;
}

it("scales several elements as one, with their text, lines, tables and groups", () => {
  const text = createTextBox("text", createFrame(3000, 1000, 1000, 1000), createTextBody([createParagraph([createTextRun("a")])]));
  text.line = { ...createShape("l", "rect", createFrame(0, 0, 1, 1)).line };
  const deck = deckOf(
    rect("a", 1000, 1000, 1000, 500),
    text,
    createGroup("g", [rect("in1", 1000, 3000, 500, 500), rect("in2", 2000, 3500, 500, 500)]),
    createTable("t", createFrame(3000, 3000, 1000, 1000), 2, 2),
    rect("other", 9000, 9000, 100, 100),
  );
  const ids = ["a", "text", "g", "t"];
  expect(selectionFrame(deck, ids)).toEqual(createFrame(1000, 1000, 3000, 3000));
  const after = applied(deck, resizeSelection(deck, ids, "se", 3000, 3000));
  expect(selectionFrame(after, ids)).toEqual(createFrame(1000, 1000, 6000, 6000));
  expect(frameOf(after, "a")).toMatchObject({ x: 1000, y: 1000, cx: 2000, cy: 1000 });
  expect(frameOf(after, "in2")).toMatchObject({ x: 3000, y: 6000, cx: 1000, cy: 1000 });
  const table = locateElement(after, "t")!.element;
  if (table.type !== "table") throw new Error("Expected a table.");
  expect(table.frame).toMatchObject({ x: 5000, y: 5000, cx: 2000, cy: 2000 });
  expect(table.columns.map((c) => c.width)).toEqual([1000, 1000]);
  const size = (d: Deck) => {
    const el = locateElement(d, "text")!.element;
    return el.type === "shape" ? el.text!.paragraphs[0]!.inlines[0]!.style.size : 0;
  };
  expect(size(after)).toBe(2 * size(deck));
  expect(frameOf(after, "other")).toEqual(frameOf(deck, "other"));
  // From the opposite corner, the other corner stays where it is.
  const inward = applied(deck, resizeSelection(deck, ids, "nw", 1500, 1500));
  expect(selectionFrame(inward, ids)).toEqual(createFrame(2500, 2500, 1500, 1500));
});

it("keeps text at 1 pt or more when elements get very small", () => {
  const deck = deckOf(
    createTextBox("a", createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("a")])])),
    rect("b", 2000000, 0, 1000000, 500000),
  );
  const after = applied(deck, resizeSelection(deck, ["a", "b"], "se", -2900000, -480000));
  const el = locateElement(after, "a")!.element;
  expect(el.type === "shape" && el.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(100);
});

it("turns several elements around their common center, and back", () => {
  const turned = rect("b", 3000, 1000, 1000, 2000);
  turned.frame.rot = 600000;
  const deck = deckOf(rect("a", 1000, 1000, 1000, 1000), turned, createGroup("g", [rect("in1", 1000, 3000, 500, 500)]));
  const ids = ["a", "b", "g"];
  const frame = selectionFrame(deck, ids),
    center = { x: frame.x + frame.cx / 2, y: frame.y + frame.cy / 2 };
  const after = applied(deck, rotateSelection(deck, ids, 5400000));
  for (const id of ids) {
    const f = frameOf(deck, id),
      n = frameOf(after, id);
    expect(n.rot).toBe(f.rot + 5400000);
    expect(Math.abs(n.x + n.cx / 2 - (center.x - (f.y + f.cy / 2 - center.y)))).toBeLessThanOrEqual(1);
    expect(Math.abs(n.y + n.cy / 2 - (center.y + (f.x + f.cx / 2 - center.x)))).toBeLessThanOrEqual(1);
  }
  // The children keep their place in the group.
  expect(frameOf(after, "in1")).toMatchObject({ x: frameOf(after, "g").x, y: frameOf(after, "g").y, rot: 0 });
  expect(frameOf(applied(deck, rotateSelection(deck, ["a"], 900000)), "a")).toEqual({ ...frameOf(deck, "a"), rot: 900000 });
});

it("refuses to turn tables, and elements that do not share a parent", () => {
  const deck = deckOf(
    rect("a", 0, 0, 10, 10),
    createTable("t", createFrame(0, 0, 100, 100)),
    createGroup("g", [rect("in1", 0, 0, 10, 10)]),
  );
  expect(() => rotateSelection(deck, ["a", "t"], 60000)).toThrow(expect.objectContaining({ code: "invalid-target" }));
  expect(() => rotateSelection(deck, ["a"], NaN)).toThrow(expect.objectContaining({ code: "invalid-angle" }));
  expect(() => resizeSelection(deck, ["a", "in1"], "se", 1, 1)).toThrow(expect.objectContaining({ code: "invalid-target" }));
  expect(() => resizeSelection(deck, ["missing"], "se", 1, 1)).toThrow(expect.objectContaining({ code: "invalid-target" }));
  expect(() => resizeSelection(deck, ["a"], "n" as "ne", 1, 1)).toThrow(expect.objectContaining({ code: "invalid-resize" }));
});

it("scales and turns a group about the box of its children, also when they moved out of its frame", () => {
  const base = deckOf(createGroup("g", [rect("in1", 1000, 1000, 1000, 1000), rect("in2", 2000, 2000, 1000, 1000)]));
  const deck = applied(base, moveBy(base, ["in2"], 1000, 1000));
  expect(frameOf(deck, "g")).toEqual(frameOf(base, "g"));
  expect(selectionFrame(deck, ["g"])).toMatchObject({ x: 1000, y: 1000, cx: 3000, cy: 3000 });
  const larger = applied(deck, resizeGroup(deck, "g", "nw", -3000, -3000));
  expect(box(larger, "g")).toEqual({ x: -2000, y: -2000, cx: 6000, cy: 6000 });
  expect(box(applied(deck, rotateSelection(deck, ["g"], 10800000)), "g")).toEqual({ x: 1000, y: 1000, cx: 3000, cy: 3000 });
});

/** A group in a group, both turned, one of them mirrored. */
function nested(): Deck {
  const inner = createGroup("inner", [rect("a", 1000, 2000, 3000, 1000), createGroup("deep", [rect("b", 6000, 5000, 1000, 2000)])]);
  inner.frame.rot = 1800000;
  inner.frame.flipH = true;
  const child = inner.children[0]!;
  child.frame.rot = 1230000;
  const outer = createGroup("outer", [inner, rect("c", 9000, 9000, 1000, 1000)]);
  outer.frame.rot = 5400000;
  return deckOf(outer, rect("top", 20000, 0, 1000, 1000));
}

it("shows elements in groups as they are on the slide, and turns the changes back exactly", () => {
  const deck = nested(),
    space = slideSpace(deck, ["a", "deep"]);
  expect(space.deck.slides[0]!.elements.map((el) => el.id)).toEqual(["a", "deep", "c", "top"]);
  // Taking the groups apart does not change how the slide looks.
  const whole = visualBounds(deck.slides[0]!.elements[0]!),
    parts = selectionFrame(space.deck, ["a", "deep", "c"]);
  for (const key of ["x", "y", "cx", "cy"] as const) expect(Math.abs(whole[key] - parts[key])).toBeLessThanOrEqual(2);
  const same = space.operations(
    ["a", "deep", "b"].map((id) => ({ type: "setElementProps", elementId: id, props: { frame: frameOf(space.deck, id) } })),
  );
  for (const op of same) if (op.type === "setElementProps") expect(op.props.frame).toEqual(frameOf(deck, op.elementId));
  expect(slideSpace(deck, ["top"]).deck).toBe(deck);
});

it("moves, scales and turns elements in turned groups as on the slide", () => {
  const deck = nested();
  const near = (after: Deck, wanted: Deck, id: string) => {
    const a = frameOf(slideSpace(after, ["a", "deep"]).deck, id),
      b = frameOf(wanted, id);
    for (const key of ["x", "y", "cx", "cy"] as const) expect(Math.abs(a[key] - b[key])).toBeLessThanOrEqual(1);
    expect([a.rot, a.flipH, a.flipV]).toEqual([b.rot, b.flipH, b.flipV]);
  };
  for (const run of [
    (d: Deck) => moveBy(d, ["a", "deep"], 500, 300),
    (d: Deck) => rotateSelection(d, ["a", "deep"], 700000),
    (d: Deck) => resizeSelection(d, ["a", "deep"], "se", 2000, 1000),
    (d: Deck) => resizeShape(locateElement(d, "a")!.element as Parameters<typeof resizeShape>[0], "e", 400, 0),
  ]) {
    const space = slideSpace(deck, ["a", "deep"]);
    const operations = run(space.deck);
    const wanted = applied(space.deck, operations),
      after = applied(deck, space.operations(operations));
    for (const id of ["a", "deep", "b"]) near(after, wanted, id);
    expect(frameOf(after, "outer")).toEqual(frameOf(deck, "outer"));
  }
});

it("aligns and spaces the children of a turned group as they look on the slide", () => {
  const group = createGroup("g", [rect("a", 0, 0, 1000, 1000), rect("b", 1500, 3000, 1000, 1000), rect("c", 9000, 5000, 1000, 1000)]);
  group.frame.rot = 5400000;
  const deck = deckOf(group);
  const aligned = applied(deck, align(deck, ["a", "b", "c"], "left"));
  const left = Math.min(...["a", "b", "c"].map((id) => box(deck, id).x));
  expect(["a", "b", "c"].map((id) => box(aligned, id).x)).toEqual([left, left, left]);
  expect(["a", "b", "c"].map((id) => box(aligned, id).y)).toEqual(["a", "b", "c"].map((id) => box(deck, id).y));
  const spaced = applied(deck, distribute(deck, ["a", "b", "c"], "vertical"));
  const tops = ["a", "b", "c"].map((id) => box(spaced, id).y).sort((p, q) => p - q);
  expect(tops[1]! - tops[0]!).toBe(tops[2]! - tops[1]!);
});
