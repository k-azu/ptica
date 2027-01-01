// The elements of layouts and masters take the same operations as those of slides.
import { expect, it } from "vitest";
import { applyOperation, locateElement } from "./apply.ts";
import { setPlainText } from "./commands.ts";
import { addConnector } from "./connectors.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { pasteElements } from "./element-clipboard.ts";
import { createEmptyDeck, createFrame, createParagraph, createShape, createTextBody, createTextRun } from "./factory.ts";
import { createMasterLayout, masterGraphics, masterPlaceholder, upsertSlideMaster } from "./masters.ts";
import { addSlide, duplicateElements, reorderElements } from "./object-commands.ts";
import { rebaseOver } from "./rebase-over.ts";
import { deleteElements, stepElements } from "./sibling-commands.ts";
import { snapMove } from "./snapping.ts";
import { changeListLevel } from "./text-format.ts";

const apply = (deck: Deck, operations: readonly Operation[]) => operations.reduce((next, op) => applyOperation(next, op).deck, deck);
const box = (id: string, x = 0) => createShape(id, "rect", createFrame(x, 0, 1000, 1000));

/** Two slides on one layout. The title of the second one was moved by hand. */
function sample(): Deck {
  let deck = createEmptyDeck();
  const background = { kind: "none" } as const;
  deck = apply(deck, upsertSlideMaster(deck, { id: "m", name: "Master", background, elements: [masterPlaceholder("m-title", "title")] }));
  deck = apply(deck, createMasterLayout(deck, "m", "l", "Layout"));
  for (const id of ["a", "b"]) deck = apply(deck, addSlide(deck, id, deck.slides.length, "l"));
  const title = titleOf(deck, "b");
  return apply(deck, [{ type: "setElementProps", elementId: title.id, props: { frame: { ...title.frame, x: 7 } } }]);
}
const elementsOf = (deck: Deck, id: string) =>
  [...deck.slides, ...deck.masterLayouts!, ...deck.masters!].find((surface) => surface.id === id)!.elements;
const titleOf = (deck: Deck, id: string) => elementsOf(deck, id).find((element) => element.placeholder?.kind === "title")!;

it("lets slides follow an element of their layout, and takes both back in one step", () => {
  const editor = new Editor(sample());
  const before = editor.deck;
  const { id, frame } = titleOf(before, "l");
  const result = editor.transact({
    operations: [{ type: "setElementProps", elementId: id, props: { frame: { ...frame, x: 5000, y: 6000 } } }],
  });
  expect(result.ok).toBe(true);
  expect(titleOf(editor.deck, "a").frame).toMatchObject({ x: 5000, y: 6000 });
  // What was set by hand stays: the frame is one property.
  expect(titleOf(editor.deck, "b").frame).toEqual(titleOf(before, "b").frame);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("lets a layout and its slides follow an element of the master", () => {
  const editor = new Editor(sample());
  const { frame } = titleOf(editor.deck, "m");
  editor.transact({ operations: [{ type: "setElementProps", elementId: "m-title", props: { frame: { ...frame, cx: 4000 } } }] });
  expect([titleOf(editor.deck, "l").frame.cx, titleOf(editor.deck, "a").frame.cx]).toEqual([4000, 4000]);
});

it("puts elements on a layout and a master, which show behind those of the slides", () => {
  let deck = sample();
  deck = apply(deck, [
    { type: "insertElement", slideId: "l", parentId: null, index: 0, element: box("on-layout") },
    { type: "insertElement", slideId: "m", parentId: null, index: 0, element: box("on-master") },
  ]);
  const shown = (id: string) =>
    masterGraphics(
      deck,
      [...deck.slides, ...deck.masterLayouts!, ...deck.masters!].find((s) => s.id === id)!,
    );
  expect(shown("a").map(({ id }) => id)).toEqual(["on-master", "on-layout"]);
  expect(shown("l").map(({ id }) => id)).toEqual(["on-master"]);
  expect(shown("m")).toEqual([]);
  deck = { ...deck, masterLayouts: deck.masterLayouts!.map((layout) => ({ ...layout, hideMasterGraphics: true })) };
  expect([shown("a"), shown("l")].map((list) => list.map(({ id }) => id))).toEqual([["on-layout"], []]);
  expect(locateElement(deck, "on-master")).toMatchObject({ surface: { id: "m" }, path: [0], parentId: null });
  expect(
    applyOperation(deck, { type: "moveElement", elementId: "on-master", slideId: "a", parentId: null, index: 0 }).changes,
  ).toMatchObject({
    scope: "all",
  });
});

it("lets a connector on a layout follow the shape at its end", () => {
  let deck = apply(sample(), [
    { type: "insertElement", slideId: "l", parentId: null, index: 0, element: box("p") },
    { type: "insertElement", slideId: "l", parentId: null, index: 1, element: box("q", 5000) },
  ]);
  deck = apply(deck, addConnector(deck, "line", "p", "q", "straight"));
  const editor = new Editor(deck);
  editor.transact({ operations: [{ type: "setElementProps", elementId: "q", props: { frame: createFrame(9000, 0, 1000, 1000) } }] });
  const line = locateElement(editor.deck, "line")!;
  expect(line.surface.id).toBe("l");
  expect([line.element.frame.x, line.element.frame.x + line.element.frame.cx]).toEqual([1000, 9000]);
});

it("copies elements between a slide and a layout, and snaps to what is beside them there", () => {
  let deck = apply(sample(), [{ type: "insertElement", slideId: "a", parentId: null, index: 0, element: box("p") }]);
  deck = apply(deck, pasteElements(deck, "l", deck, ["p"], 3000, 3000).operations);
  const pasted = elementsOf(deck, "l").at(-1)!;
  expect(pasted.frame).toMatchObject({ x: 3000, y: 3000 });
  deck = apply(deck, [{ type: "insertElement", slideId: "l", parentId: null, index: 0, element: box("beside", 20000) }]);
  expect(snapMove(deck, ["beside"], -16980, 0, 50).dx).toBe(-17000);
});

it("duplicates, orders and deletes elements on a layout among those beside them", () => {
  let deck = sample();
  deck = apply(
    deck,
    ["one", "two"].map((id) => ({ type: "insertElement", slideId: "l", parentId: null, index: 9, element: box(id) }) as const),
  );
  const [title] = elementsOf(deck, "l");
  const order = () => elementsOf(deck, "l").map(({ id }) => (id === title!.id ? "title" : id));
  expect(order()).toEqual(["title", "one", "two"]);
  deck = apply(deck, reorderElements(deck, ["two"], "back"));
  deck = apply(deck, stepElements(deck, ["title", title!.id], "forward"));
  expect(order()).toEqual(["two", "one", "title"]);
  deck = apply(deck, duplicateElements(deck, ["one"]));
  expect(elementsOf(deck, "l")).toHaveLength(4);
  deck = apply(deck, deleteElements(deck, ["one", "two"]));
  expect(elementsOf(deck, "l")).toHaveLength(2);
  expect(elementsOf(deck, "a")).toHaveLength(1);
});

it("moves a bullet of a layout to the format that the master has for the level", () => {
  let deck = createEmptyDeck();
  const level = (n: number) =>
    createParagraph([createTextRun("x")], { level: n, marginLeft: 1000 * (n + 1), bullet: { kind: "char", char: "•", size: 100000 } });
  const body = { ...masterPlaceholder("m-body", "body"), text: createTextBody([level(0), level(1)]) };
  deck = apply(deck, upsertSlideMaster(deck, { id: "m", name: "Master", background: { kind: "none" }, elements: [body] }));
  deck = apply(deck, createMasterLayout(deck, "m", "l", "Layout"));
  const { id } = elementsOf(deck, "l")[0]!;
  deck = apply(deck, changeListLevel(deck, { elementId: id, from: 0, to: 0 }, 1));
  const element = locateElement(deck, id)!.element;
  expect(element.type === "shape" && element.text!.paragraphs[0]).toMatchObject({ level: 1, marginLeft: 2000 });
});

it("finds the conflict of a proposal with a change of the same layout", () => {
  const editor = new Editor(sample());
  const { id, frame } = titleOf(editor.deck, "l");
  const { version } = editor;
  const move = (x: number): Operation[] => [{ type: "setElementProps", elementId: id, props: { frame: { ...frame, x } } }];
  editor.transact({ operations: move(5000) });
  const proposal = editor.propose({ baseVersion: version, operations: move(6000), origin: "llm" });
  expect(proposal.conflicts.map(({ target }) => target)).toContain("deck:masterLayouts");
});

it("keeps what a person puts on a layout while another change of the layout comes in", () => {
  const start = sample();
  const added: Operation = { type: "insertElement", slideId: "l", parentId: null, index: 0, element: box("mine") };
  const current = apply(start, [{ type: "insertElement", slideId: "l", parentId: null, index: 0, element: box("theirs") }]);
  const over = rebaseOver(start, [added], current);
  expect(over.dropped).toEqual([]);
  expect(elementsOf(over.deck, "l").map(({ id }) => id)).toEqual(expect.arrayContaining(["mine", "theirs"]));
  // Without the layout the element has nowhere to go, and is not counted as refused.
  const gone: Deck = { ...start, slides: [], masterLayouts: [] };
  expect(rebaseOver(start, [added], gone)).toMatchObject({ dropped: [0], refused: [] });
});

it("joins equal runs of text on a layout like on a slide, so that a later change is taken back exactly", () => {
  const split = structuredClone(sample());
  const [layout] = split.masterLayouts!;
  const title = titleOf(split, "l");
  if (title.type !== "shape" || !title.text) throw new Error("The layout has no title.");
  const [paragraph] = title.text.paragraphs;
  paragraph!.inlines = ["Ti", "tle"].map((text) => ({ type: "text", text, style: paragraph!.endStyle }));
  const joined = { text: { paragraphs: [{ inlines: [{ text: "Title" }] }] } };
  expect(titleOf(new Editor(split).deck, "l")).toMatchObject(joined);
  const editor = new Editor(sample());
  expect(editor.transact({ operations: [{ type: "setDeckProps", props: { masterLayouts: [layout!] } }] }).ok).toBe(true);
  const before = editor.deck;
  expect(titleOf(before, "l")).toMatchObject(joined);
  expect(editor.transact({ operations: setPlainText(before, { elementId: title.id }, "T") }).ok).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
});
