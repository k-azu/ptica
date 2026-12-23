// An edit that must win on a document that another one changed meanwhile.
import {
  addConnector,
  addSection,
  addSlide,
  addStandardMaster,
  applyMasterLayout,
  applyOperation,
  changeTableAxis,
  createEmptyDeck,
  createFrame,
  createGroup,
  createMasterLayout,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  deleteMasterLayout,
  Editor,
  getTextBody,
  insertText,
  locateElement,
  moveBy,
  type Operation,
  rebaseOver,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const text = (value: string) => createTextBody([createParagraph([createTextRun(value)])]);
const box = (id: string, y = 0) => createShape(id, "rect", createFrame(0, y, 900000, 300000), { text: text(id) });
const set = (elementId: string, value: string): Operation => ({ type: "setElementProps", elementId, props: { text: text(value) } });
const plain = (deck: Deck, id: string, cellId?: string) =>
  getTextBody(deck, id, cellId)
    .paragraphs.map((p) => p.inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join(""))
    .join("\n");

/** Slide s1 with the shapes a and b, and slide s2 with c. */
function sample(...more: ((deck: Deck) => Operation[])[]): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1", [box("a"), box("b", 500000)]), createSlide("s2", [box("c")]));
  return edited(deck, ...more);
}
/** The document after edits that the editor takes, one after the other. */
function edited(deck: Deck, ...edits: ((deck: Deck) => Operation[])[]): Deck {
  const editor = new Editor(deck);
  for (const edit of edits) expect(editor.transact({ operations: edit(editor.deck) })).toMatchObject({ ok: true });
  return editor.deck;
}
/** Puts an edit for `start` over what the other side made of it. The editor must take the result as it is. */
function over(start: Deck, own: (deck: Deck) => Operation[], other: (deck: Deck) => Operation[]) {
  const current = edited(start, other);
  const operations = own(start);
  const result = rebaseOver(start, operations, current);
  expect(edited(current, () => result.operations)).toEqual(result.deck);
  // The same edit over its own result has nothing left to do.
  expect(rebaseOver(start, operations, result.deck).deck).toEqual(result.deck);
  return result;
}

it("keeps both sides where they changed different shapes", () => {
  const { deck, conflict, dropped } = over(
    sample(),
    (d) => insertText(d, { elementId: "a" }, 1, "!"),
    () => [set("b", "other")],
  );
  expect([plain(deck, "a"), plain(deck, "b"), conflict, dropped]).toEqual(["a!", "other", false, []]);
});

it("gives a text that both sides changed the text of the edit, and keeps the rest of the shape", () => {
  const { deck, conflict } = over(
    sample(),
    (d) => insertText(d, { elementId: "a" }, 1, "!"),
    (d) => [
      set("a", "Longer than before"),
      { type: "setTextBodyProps", elementId: "a", props: { anchor: "bottom" } },
      ...moveBy(d, ["a"], 7, 0),
    ],
  );
  expect([plain(deck, "a"), getTextBody(deck, "a").anchor, locateElement(deck, "a")!.element.frame.x, conflict]).toEqual([
    "a!",
    "bottom",
    7,
    true,
  ]);
});

it("does the same in a cell of a table, and leaves the other cells", () => {
  const start = sample((d) => [
    {
      type: "insertElement",
      slideId: d.slides[0]!.id,
      parentId: null,
      index: 0,
      element: createTable("t", createFrame(0, 0, 900000, 900000), 2, 2),
    },
  ]);
  const [first, second] = ["t.r0c0", "t.r0c1"];
  const { deck } = over(
    start,
    (d) => {
      const typed = insertText(d, { elementId: "t", cellId: first }, 0, "mine");
      return [
        ...typed,
        ...insertText(
          edited(d, () => typed),
          { elementId: "t", cellId: first },
          4,
          "!",
        ),
      ];
    },
    (d) => [
      ...insertText(d, { elementId: "t", cellId: first }, 0, "theirs"),
      ...insertText(d, { elementId: "t", cellId: second }, 0, "theirs"),
    ],
  );
  expect([plain(deck, "t", first), plain(deck, "t", second)]).toEqual(["mine!", "theirs"]);
});

it("leaves out what has no target any more, and says which", () => {
  const { deck, dropped } = over(
    sample(),
    () => [set("a", "mine"), set("b", "mine")],
    () => [{ type: "deleteElement", elementId: "a" }],
  );
  expect([locateElement(deck, "a"), plain(deck, "b"), dropped]).toEqual([undefined, "mine", [0]]);
});

it("adds a row to a table that got another column", () => {
  const start = sample(() => [
    { type: "insertElement", slideId: "s1", parentId: null, index: 0, element: createTable("t", createFrame(0, 0, 900000, 900000), 2, 2) },
  ]);
  const { deck, dropped } = over(
    start,
    (d) => changeTableAxis(d, "t", "row", 0, "insert"),
    (d) => changeTableAxis(d, "t", "column", 0, "insert"),
  );
  const table = locateElement(deck, "t")!.element;
  expect([table.type === "table" && [table.rows.length, table.columns.length], dropped]).toEqual([[3, 3], []]);
});

it("draws a line to a shape that is gone without that end", () => {
  const { deck, dropped } = over(
    sample(),
    (d) => addConnector(d, "line", "a", "b"),
    () => [{ type: "deleteElement", elementId: "b" }],
  );
  const line = locateElement(deck, "line")!.element;
  expect([line.type === "shape" && Object.keys(line.connections ?? {}), dropped]).toEqual([["start"], []]);
});

it("removes a group that both sides together empty", () => {
  const start = sample(() => [
    { type: "insertElement", slideId: "s1", parentId: null, index: 0, element: createGroup("g", [box("x"), box("y", 500000)]) },
  ]);
  const { deck } = over(
    start,
    () => [{ type: "deleteElement", elementId: "x" }],
    () => [{ type: "deleteElement", elementId: "y" }],
  );
  expect(locateElement(deck, "g")).toBeUndefined();
});

it("keeps a slide whose layout was deleted, and a layout that is in use", () => {
  const start = sample(
    (d) => addStandardMaster(d, "m"),
    (d) => createMasterLayout(d, "m", "own", "Own"),
  );
  const slide = over(
    start,
    (d) => addSlide(d, "n", 2, "own"),
    (d) => deleteMasterLayout(d, "own"),
  );
  expect(slide.deck.slides.map((s) => [s.id, s.masterLayoutId])).toContainEqual(["n", undefined]);
  const layout = over(
    start,
    (d) => deleteMasterLayout(d, "own"),
    (d) => applyMasterLayout(d, "s1", "own"),
  );
  expect(layout.deck.masterLayouts!.map((l) => l.id)).toContain("own");
});

it("keeps the operations that only work together when another one is refused", () => {
  const start = sample(
    (d) => addStandardMaster(d, "m"),
    (d) => applyMasterLayout(d, "s1", "m.layout2"),
  );
  const { deck, dropped } = over(
    start,
    (d) => {
      const applied = applyMasterLayout(d, "s1", "m.layout3");
      expect(applied.length).toBeGreaterThan(1);
      return [
        ...applied,
        ...deleteMasterLayout(
          edited(d, () => applied),
          "m.layout2",
        ),
      ];
    },
    (d) => applyMasterLayout(d, "s2", "m.layout2"),
  );
  expect(deck.slides.map((slide) => slide.masterLayoutId)).toEqual(["m.layout3", "m.layout2"]);
  expect(deck.masterLayouts!.map(({ id }) => id)).toContain("m.layout2");
  expect(dropped).toHaveLength(1);
});

it("keeps the other operations when the sections cannot be set", () => {
  const { deck, dropped } = over(
    sample(),
    (d) => [...addSection(d, "one", "One", "s1"), set("a", "mine")],
    () => [set("a", "theirs"), { type: "insertElement", slideId: "s2", parentId: null, index: 0, element: box("one") }],
  );
  expect([plain(deck, "a"), deck.sections, dropped]).toEqual(["mine", undefined, [0]]);
});

it("gives slides of both sides one place in the order and in the sections", () => {
  const start = sample(
    (d) => addSection(d, "one", "One", "s1"),
    (d) => addSection(d, "two", "Two", "s2"),
  );
  const { deck } = over(
    start,
    (d) => [
      { type: "insertSlide", index: 1, slide: createSlide("mine") },
      { type: "setDeckProps", props: { sections: [{ ...d.sections![0]!, slideIds: ["s1", "mine"] }, d.sections![1]!] } },
    ],
    () => [{ type: "insertSlide", index: 1, slide: createSlide("theirs") }],
  );
  expect(deck.sections!.map((section) => [section.id, section.slideIds])).toEqual([
    ["one", ["s1", "theirs", "mine"]],
    ["two", ["s2"]],
  ]);
});

it("takes a fill that only the model of the editor allows", () => {
  const stops = [0, 100000].map((position) => ({ position, color: { kind: "rgb" as const, value: "FF0000" } }));
  const focus = { left: 20000, top: 20000, right: 20000, bottom: 20000 };
  const glow = createShape("glow", "rect", createFrame(0, 0, 900000, 300000), {
    fill: { kind: "gradient", angle: 0, scaled: false, stops, path: { kind: "circle", focus } },
  });
  const insert: Operation = { type: "insertElement", slideId: "s1", parentId: null, index: 0, element: glow };
  const start = sample();
  const { deck, dropped } = rebaseOver(start, [insert], applyOperation(start, set("c", "other")).deck);
  expect([locateElement(deck, "glow")?.element, dropped]).toEqual([glow, []]);
});

it("refuses operations that do not apply to the document they were written for", () => {
  const start = sample();
  const current = applyOperation(start, set("a", "other")).deck;
  expect(() => rebaseOver(start, [{ type: "deleteElement", elementId: "none" }], current)).toThrow(
    expect.objectContaining({ code: "not-found" }),
  );
});

it("inserts an element into a group that moved to another slide", () => {
  const group = createGroup("g", [box("g1")]);
  const start = sample(() => [{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element: group }]);
  const { deck, dropped, refused } = over(
    start,
    () => [{ type: "insertElement", slideId: "s1", parentId: "g", index: 1, element: box("g2") }],
    () => [{ type: "moveElement", elementId: "g", slideId: "s2", parentId: null, index: 0 }],
  );
  expect([dropped, refused]).toEqual([[], []]);
  const found = locateElement(deck, "g2");
  expect(found?.parentId).toBe("g");
  expect(deck.slides[found!.slideIndex]!.id).toBe("s2");
});
