// A host can pass objects that contain themselves. JSON cannot, so these come only from code. The checks report where the
// cycle closes instead of overflowing the stack, and leave the editor as it was.

import {
  addStandardMaster,
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  createTemplateSet,
  type Deck,
  Editor,
  type GroupElement,
  migrateDeck,
  type Operation,
  validateDeck,
  validateOperations,
  validateTemplateSet,
} from "@ptica/core";
import { describe, expect, it } from "vitest";

const frame = createFrame(0, 0, 1000, 1000);
const shape = (id: string) => createShape(id, "rect", frame);

function cyclicGroup(): GroupElement {
  const group = createGroup("g", [shape("child")]);
  (group.children as unknown[]).push(group);
  return group;
}

function cyclicLayout() {
  const rows = { type: "rows", gap: 0, padding: 0, children: [] as unknown[] };
  rows.children.push(rows);
  return rows;
}

function cyclicJson() {
  const data: Record<string, unknown> = { items: [] };
  (data.items as unknown[]).push(data);
  return data;
}

function editor(): Editor {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [shape("a")]));
  return new Editor(deck);
}

const cyclic = (path: (string | number)[]) => [expect.objectContaining({ severity: "error", code: "cyclic-reference", path })];

describe("documents", () => {
  function withCyclicGroup(): Deck {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [cyclicGroup()]));
    return deck;
  }

  it("reports a group that contains itself", async () => {
    expect(validateDeck(withCyclicGroup())).toEqual(cyclic(["slides", 0, "elements", 0, "children", 1]));
    expect(() => new Editor(withCyclicGroup())).toThrow(/cyclic-reference/);
    await expect(Editor.create(withCyclicGroup(), { yieldControl: async () => {} })).rejects.toThrow(/cyclic-reference/);
    expect(() => migrateDeck(withCyclicGroup())).toThrow(/refers to itself/);
  });

  it("reports a group in a slide master that contains itself", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape("a")]));
    const editor = new Editor(deck);
    expect(editor.transact({ operations: addStandardMaster(editor.deck, "m") }).ok).toBe(true);
    const [master, ...others] = editor.deck.masters!;
    const broken: Deck = { ...editor.deck, masters: [{ ...master!, elements: [...master!.elements, cyclicGroup()] }, ...others] };
    expect(validateDeck(broken)).toEqual(cyclic(["masters", 0, "elements", master!.elements.length, "children", 1]));
  });

  it("reports a slide layout that contains itself", () => {
    const deck = createEmptyDeck();
    deck.slides.push({ ...createSlide("s", [shape("a")]), layout: cyclicLayout() as never });
    expect(validateDeck(deck)).toEqual(cyclic(["slides", 0, "layout", "children", 0]));
  });

  it("reports a template set whose document contains itself", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape("a")]));
    const set = createTemplateSet(deck, "Brand", [{ slideId: "s", name: "Body" }]);
    (set.deck.slides[0]!.elements as unknown[]).push(cyclicGroup());
    expect(validateTemplateSet(set)).toEqual(cyclic(["deck", "slides", 0, "elements", 1, "children", 1]));
  });

  it("accepts an object that appears in several places without containing itself", () => {
    const deck = createEmptyDeck();
    const shared = { kind: "solid", color: { kind: "rgb", value: "FF0000" } };
    const a = { ...shape("a"), fill: shared };
    const b = { ...shape("b"), fill: shared };
    deck.slides.push(createSlide("s", [a as never, createGroup("g", [b as never])]));
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
  });
});

describe("operations", () => {
  it("rejects an inserted group that contains itself and keeps the document", () => {
    const target = editor();
    const before = target.deck;
    const insert: Operation = { type: "insertElement", slideId: "s", parentId: null, index: 1, element: cyclicGroup() };
    expect(target.transact({ operations: [insert] })).toMatchObject({
      ok: false,
      errors: cyclic(["operations", 0, "element", "children", 1]),
    });
    expect(target.propose({ baseVersion: 0, operations: [insert] }).errors).toEqual(cyclic(["operations", 0, "element", "children", 1]));
    expect(target.deck).toBe(before);
    expect(target.version).toBe(0);
    expect(target.transact({ operations: [{ type: "setElementProps", elementId: "a", props: { name: "Next" } }] }).ok).toBe(true);
  });

  it("rejects a slide layout that contains itself", () => {
    const target = editor();
    const result = target.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: cyclicLayout() as never } }] });
    expect(result).toMatchObject({ ok: false, errors: cyclic(["operations", 0, "props", "layout", "children", 0]) });
  });

  it("rejects extension data that contains itself", () => {
    const data = cyclicJson() as never;
    expect(validateOperations([{ type: "setCustomData", elementId: "c", dataVersion: 1, data }])).toEqual(
      cyclic(["operations", 0, "data", "items", 0]),
    );
    const binding = { extension: "test:a", dataVersion: 1, data, elements: {} };
    expect(validateOperations([{ type: "setElementProps", elementId: "g", props: { binding } }])).toEqual(
      cyclic(["operations", 0, "props", "binding", "data", "items", 0]),
    );
    const custom = {
      type: "custom",
      id: "c",
      frame,
      extension: "test:a",
      dataVersion: 1,
      data,
      references: { assets: {}, elements: {} },
    };
    expect(validateOperations([{ type: "insertElement", slideId: "s", parentId: null, index: 0, element: custom as never }])).toEqual(
      cyclic(["operations", 0, "element", "data", "items", 0]),
    );
  });
});
