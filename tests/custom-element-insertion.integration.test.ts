// @vitest-environment happy-dom
// A UI inserts a custom element by its extension and input. The definition's create builds it at its aspect ratio.
import { type CanvasChange, SlideCanvas } from "@ptica/canvas";
import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createSlide,
  defineCustomElement,
  Editor,
  ExtensionRegistry,
  insertionFrame,
  points,
} from "@ptica/core/app-api";
import Type from "typebox";
import { afterEach, expect, it } from "vitest";

const Label = Type.Object({ text: Type.String({ minLength: 1 }) }, { additionalProperties: false });
const extensions = () =>
  new ExtensionRegistry({
    elements: [
      defineCustomElement({
        id: "test:label",
        version: 1,
        schema: Label,
        create: { description: "Label", schema: Label, aspectRatio: 4, build: (input) => ({ data: input, name: input.text }) },
      }),
      defineCustomElement({
        id: "test:free",
        version: 1,
        schema: Label,
        create: { description: "Label without a ratio", schema: Label, build: (input) => ({ data: input }) },
      }),
      defineCustomElement({
        id: "test:card",
        version: 1,
        schema: Label,
        create: { description: "Card", schema: Label, aspectRatio: 2, defaultWidth: points(300), build: (input) => ({ data: input }) },
      }),
    ],
  });

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

function mount(slides = ["A", "B"]) {
  const deck = createEmptyDeck();
  deck.slides.push(...slides.map((id) => createSlide(id)));
  const editor = new Editor(deck, { extensions: extensions() });
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  const changes: CanvasChange[] = [];
  canvas.subscribe((change) => changes.push(change));
  return { editor, canvas, root, changes };
}

it("builds the element with create at the definition's aspect ratio on the shown slide and selects it", () => {
  const { editor, canvas, changes } = mount();
  canvas.selectSlide(1);
  changes.length = 0;
  canvas.insert({ kind: "custom", extension: "test:label", input: { text: "Hello" }, name: "Insert a label" });
  const [element] = editor.deck.slides[1]!.elements as CustomElement[];
  expect(element).toMatchObject({ extension: "test:label", name: "Hello", data: { text: "Hello" } });
  expect(element!.frame).toEqual(insertionFrame(editor.deck.slideSize, { aspectRatio: 4 }));
  expect(editor.deck.slides[0]!.elements).toEqual([]);
  expect(canvas.state.selection).toEqual([element!.id]);
  expect(changes).toHaveLength(1);
  canvas.undo();
  expect(editor.deck.slides[1]!.elements).toEqual([]);
});

it("fills the inset area of the slide when the definition has no aspect ratio", () => {
  const { editor, canvas } = mount();
  canvas.insert({ kind: "custom", extension: "test:free", input: { text: "Free" }, name: "Label" });
  expect(editor.deck.slides[0]!.elements[0]!.frame).toEqual(insertionFrame(editor.deck.slideSize));
});

it("inserts the element at the definition's default width, centered on the slide", () => {
  const { editor, canvas } = mount();
  canvas.insert({ kind: "custom", extension: "test:card", input: { text: "Card" }, name: "Label" });
  expect(editor.deck.slides[0]!.elements[0]!.frame).toEqual(createFrame(points(330), points(195), points(300), points(150)));
});

it("adds the first slide of an empty document in the same undo step", () => {
  const { editor, canvas } = mount([]);
  canvas.insert({ kind: "custom", extension: "test:label", input: { text: "First" }, name: "Label" });
  expect(editor.deck.slides.map((slide) => slide.elements.length)).toEqual([1]);
  canvas.undo();
  expect(editor.deck.slides).toEqual([]);
});

it("shows invalid input and an unknown extension on the status line and inserts nothing", () => {
  const { editor, canvas } = mount();
  canvas.insert({ kind: "custom", extension: "test:label", input: { text: "" }, name: "Label" });
  expect(canvas.view.layout.status.hasAttribute("data-error")).toBe(true);
  canvas.insert({ kind: "custom", extension: "test:missing", input: {}, name: "Label" });
  expect(canvas.view.layout.status.textContent).toContain("この文書を作ったアプリで編集してください");
  expect(editor.deck.slides.flatMap((slide) => slide.elements)).toEqual([]);
  expect(editor.canUndo).toBe(false);
});
