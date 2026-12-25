import { expect, it } from "vitest";
import { setPlainText } from "./commands.ts";
import { createDeck } from "./deck.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ShapeElement, TextBody } from "./drawing-view.ts";
import { Editor } from "./editor.ts";
import { createFrame, createShape, points } from "./factory.ts";
import {
  duplicateMasterLayout,
  followingSlides,
  moveMasterLayout,
  placeholderPrompt,
  setPlaceholderKind,
  setPlaceholderPrompt,
} from "./layouts.ts";
import { addPlaceholder, addStandardMaster, masterPlaceholder, withBodyLevels } from "./masters.ts";
import { addSlide } from "./object-commands.ts";
import { findSurface } from "./surface.ts";
import { setTextStyle } from "./text-format.ts";

const run = (editor: Editor, operations: Operation[]) => expect(editor.transact({ operations })).toMatchObject({ ok: true });
const names = (deck: Deck) => deck.masterLayouts!.map(({ name }) => name);
const shape = (deck: Deck, surfaceId: string, kind: string) =>
  findSurface(deck, surfaceId)!.elements.find((element): element is ShapeElement => element.placeholder?.kind === kind)!;
const plainText = ({ paragraphs }: TextBody) =>
  paragraphs.map(({ inlines }) => inlines.map((inline) => (inline.type === "text" ? inline.text : "\n")).join("")).join("\n");
const textOf = (deck: Deck, surfaceId: string, kind: string) => plainText(shape(deck, surfaceId, kind).text!);
const LAYOUT = "standard.layout1";

/** Two slides on the first layout, and one on the second. */
function sample(): Editor {
  const editor = new Editor(createDeck());
  for (const [id, layout] of [
    ["a", LAYOUT],
    ["b", LAYOUT],
    ["c", "standard.layout2"],
  ] as const)
    run(editor, addSlide(editor.deck, id, editor.deck.slides.length, layout));
  return editor;
}

it("duplicates a layout behind it, with elements of its own that follow the same master", () => {
  const editor = sample();
  const before = editor.deck;
  run(editor, duplicateMasterLayout(before, LAYOUT, "copy", "Copy"));
  expect(names(editor.deck).slice(0, 3)).toEqual([names(before)[0], "Copy", names(before)[1]]);
  const [original, copy] = [shape(editor.deck, LAYOUT, "title"), shape(editor.deck, "copy", "title")];
  expect(copy).toEqual({ ...original, id: copy.id });
  expect(copy.id).not.toBe(original.id);
  expect(followingSlides(editor.deck, "copy")).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("moves a layout among those of its master only", () => {
  const editor = new Editor(createDeck());
  run(editor, addStandardMaster(editor.deck, "other"));
  const before = names(editor.deck);
  run(editor, moveMasterLayout(editor.deck, LAYOUT, 1));
  expect(names(editor.deck)).toEqual([before[1], before[0], ...before.slice(2)]);
  expect(moveMasterLayout(editor.deck, "standard.layout2", -1)).toEqual([]);
  expect(moveMasterLayout(editor.deck, "standard.layout6", 1)).toEqual([]);
  expect(moveMasterLayout(editor.deck, "other.layout1", -1)).toEqual([]);
});

it("names the slides that a layout, a master or an element of them shows on", () => {
  const editor = sample();
  const logo = createShape("logo", "rect", createFrame(0, 0, 1000, 1000));
  run(editor, [
    { type: "insertElement", slideId: "standard", parentId: null, index: 0, element: logo },
    { type: "setSlideProps", slideId: "a", props: { hideMasterGraphics: true } },
    { type: "deleteElement", elementId: shape(editor.deck, "b", "title").id },
  ]);
  const { deck } = editor;
  const ids = (...args: [string, string[]?]) => followingSlides(deck, ...args).map(({ id }) => id);
  expect(ids("standard")).toEqual(["a", "b", "c"]);
  expect(ids(LAYOUT)).toEqual(["a", "b"]);
  expect(ids("standard", ["logo"])).toEqual(["b", "c"]);
  expect(ids(LAYOUT, [shape(deck, LAYOUT, "title").id])).toEqual(["a"]);
  expect(ids("standard", [shape(deck, "standard", "title").id])).toEqual(["a", "c"]);
  expect(ids("standard", ["logo", shape(deck, "standard", "title").id])).toEqual(["a", "b", "c"]);
});

it("puts a placeholder that follows its master in a free place, and an empty one on the slides", () => {
  const editor = sample();
  const title = shape(editor.deck, "standard", "title");
  run(editor, setTextStyle(editor.deck, { elementId: title.id }, { size: 5000 }));
  run(editor, addPlaceholder(editor.deck, "standard.layout6", "new", "title"));
  const added = shape(editor.deck, "standard.layout6", "title");
  expect(added).toMatchObject({ id: "new", placeholder: { kind: "title", sourceId: title.id } });
  expect(added.text!.paragraphs[0]!.endStyle.size).toBe(5000);

  for (const id of ["first", "second"]) run(editor, addPlaceholder(editor.deck, LAYOUT, id, "picture"));
  const [first, second] = findSurface(editor.deck, LAYOUT)!.elements.slice(-2);
  expect(second!.frame).toMatchObject({ x: first!.frame.x + points(12), y: first!.frame.y + points(12) });
  expect(
    findSurface(editor.deck, "a")!
      .elements.map(({ placeholder }) => placeholder?.sourceId)
      .slice(-2),
  ).toEqual(["first", "second"]);
});

it("hands the prompt of a master down to its layouts until they have their own, and never to the text of slides", () => {
  const editor = sample();
  const before = editor.deck;
  const prompt = (surfaceId: string, text: string) =>
    run(editor, setPlainText(editor.deck, { elementId: shape(editor.deck, surfaceId, "title").id }, text));
  prompt("standard", "Click here");
  expect([LAYOUT, "standard.layout2"].map((id) => textOf(editor.deck, id, "title"))).toEqual(["Click here", "Click here"]);
  prompt(LAYOUT, "The topic");
  prompt("standard", "Title");
  expect([LAYOUT, "standard.layout2"].map((id) => textOf(editor.deck, id, "title"))).toEqual(["The topic", "Title"]);
  expect(editor.deck.slides).toEqual(before.slides);
  run(editor, addSlide(editor.deck, "new", 0, LAYOUT));
  expect(textOf(editor.deck, "new", "title")).toBe("");
});

it("keeps what a person formatted in the prompt of a layout when the format of the master changes", () => {
  const editor = sample();
  const [parent, own] = ["standard", LAYOUT].map((id) => shape(editor.deck, id, "title").id) as [string, string];
  run(editor, setPlainText(editor.deck, { elementId: parent }, "Title"));
  run(editor, [{ type: "formatText", elementId: own, from: 0, to: 5, style: { bold: true } }]);
  run(editor, [{ type: "formatText", elementId: parent, from: 0, to: 5, style: { italic: true } }]);
  const [inline] = shape(editor.deck, LAYOUT, "title").text!.paragraphs[0]!.inlines;
  expect(inline).toMatchObject({ text: "Title", style: { bold: true, italic: true } });
});

it("turns the empty placeholders of slides into another kind, and keeps what a person put into them", () => {
  const editor = sample();
  const body = shape(editor.deck, LAYOUT, "body");
  const written = shape(editor.deck, "b", "body");
  run(editor, setPlainText(editor.deck, { elementId: written.id }, "Mine"));
  const before = editor.deck;
  run(editor, setPlaceholderKind(before, body.id, "picture"));
  expect(shape(editor.deck, LAYOUT, "picture")).toMatchObject({ id: body.id, role: "none", placeholder: { kind: "picture" } });
  expect(shape(editor.deck, "a", "picture").placeholder).toEqual({ kind: "picture", sourceId: body.id });
  const kept = findSurface(editor.deck, "b")!.elements.find(({ id }) => id === written.id) as ShapeElement;
  expect(kept.placeholder).toBeUndefined();
  expect(plainText(kept.text!)).toBe("Mine");
  editor.undo();
  expect(editor.deck).toEqual(before);

  // The number that the document fills in is nothing that a person wrote.
  run(editor, setPlaceholderKind(editor.deck, body.id, "slideNumber"));
  expect(shape(editor.deck, "a", "slideNumber").pageNumber).toEqual({ visible: true });
  run(editor, setPlaceholderKind(editor.deck, body.id, "body"));
  const back = shape(editor.deck, "a", "body");
  expect(back.pageNumber).toBeUndefined();
  expect(back.placeholder!.sourceId).toBe(body.id);
  expect(shape(editor.deck, LAYOUT, "body").placeholder).toEqual(body.placeholder);
});

it("takes a shadow off the slides with that of their layout", () => {
  const editor = sample();
  const { id } = shape(editor.deck, LAYOUT, "title");
  const shadow = { color: { kind: "theme", value: "dk1" }, blurRadius: 1, distance: 1, angle: 0, rotateWithShape: false } as const;
  run(editor, [{ type: "setElementProps", elementId: id, props: { shadow } }]);
  expect(shape(editor.deck, "a", "title").shadow).toEqual(shadow);
  run(editor, [{ type: "setElementProps", elementId: id, props: { shadow: null } }]);
  expect(shape(editor.deck, "a", "title").shadow).toBeUndefined();
});

it("gives a body placeholder an empty paragraph for each list level, and keeps those it has", () => {
  const body = masterPlaceholder("body", "body");
  const filled = withBodyLevels(body);
  expect(filled.text!.paragraphs.map(({ level }) => level)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8]);
  expect(filled.text!.paragraphs[0]).toEqual(body.text!.paragraphs[0]);
  expect(withBodyLevels(filled)).toBe(filled);
  const title = masterPlaceholder("title", "title");
  expect(withBodyLevels(title)).toBe(title);
});

it("sets the prompt of one list level, and leaves the other levels and the format as they are", () => {
  const editor = sample();
  const { id } = shape(editor.deck, "standard", "body");
  const body = () => shape(editor.deck, "standard", "body");
  const format = () => body().text!.paragraphs.map(({ inlines: _, ...paragraph }) => paragraph);
  run(editor, setPlaceholderPrompt(editor.deck, id, "要点を書く"));
  const before = format();
  run(editor, setPlaceholderPrompt(editor.deck, id, "補足\n出典", 1));
  expect([0, 1, 2].map((level) => placeholderPrompt(body(), level))).toEqual(["要点を書く", "補足\n出典", ""]);
  expect(format()).toEqual(before.toSpliced(1, 0, before[1]!));
  // A layout without words of its own says the same.
  expect(placeholderPrompt(shape(editor.deck, LAYOUT, "body"))).toBe("要点を書く");
  run(editor, setPlaceholderPrompt(editor.deck, id, "", 1));
  expect(format()).toEqual(before);
  expect(setPlaceholderPrompt(editor.deck, id, "要点を書く")).toEqual([]);
  expect(() => setPlaceholderPrompt(editor.deck, shape(editor.deck, "a", "body").id, "x")).toThrow("Not a placeholder");
});
