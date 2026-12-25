// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import type { KeyPress } from "./key-table.ts";
import { SlideCanvas } from "./slide-canvas.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

function mount() {
  const frame = createFrame(0, 0, 3000000, 900000);
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox(
        "text",
        frame,
        createTextBody([createParagraph([createTextRun("大", { size: 2800 }), createTextRun("小", { size: 1100 })])]),
      ),
      createShape("a", "rect", frame),
      createShape("b", "rect", frame),
      createTable("table", frame, 1, 2),
    ]),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  canvases.push(canvas);
  const slide = root.querySelector(".pg-canvas")!;
  const press = ({ key, mod, shift }: KeyPress, target = slide) =>
    target.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: !!mod, shiftKey: !!shift, bubbles: true, cancelable: true }));
  const order = () => canvas.editor.deck.slides[0]!.elements.map(({ id }) => id).join(" ");
  const sizes = (id: string, cell?: string) =>
    getTextBody(canvas.editor.deck, id, cell).paragraphs.map(({ inlines, endStyle }) => [
      ...inlines.map(({ style }) => style.size),
      endStyle.size,
    ]);
  return { canvas, root, press, order, sizes };
}

it("moves what is selected forward and backward, and with Shift to the ends, also as Shift changes the key", () => {
  const { canvas, press, order } = mount();
  canvas.select(["a"]);
  press({ key: "]", mod: true });
  expect(order()).toBe("text b a table");
  press({ key: "[", mod: true });
  press({ key: "[", mod: true });
  expect(order()).toBe("a text b table");
  press({ key: "}", mod: true, shift: true });
  expect(order()).toBe("text b table a");
  press({ key: "{", mod: true, shift: true });
  expect(order()).toBe("a text b table");
  expect(canvas.state.selection).toEqual(["a"]);
});

it("steps each size of the text of what is selected, as one step of undo for presses that follow each other", () => {
  const { canvas, press, sizes } = mount();
  const before = sizes("text");
  canvas.select(["text", "a"]);
  press({ key: ">", mod: true, shift: true });
  expect(sizes("text")[0]!.slice(0, 2)).toEqual([3200, 1200]);
  press({ key: ">", mod: true, shift: true });
  press({ key: "<", mod: true, shift: true });
  expect(sizes("text")[0]!.slice(0, 2)).toEqual([3200, 1200]);
  canvas.undo();
  expect(sizes("text")).toEqual(before);
});

it("steps the sizes of the selected cells alone", () => {
  const { canvas, press, sizes } = mount();
  const table = canvas.editor.deck.slides[0]!.elements[3]!;
  const cells = table.type === "table" ? table.cells.map(({ id }) => id) : [];
  const [size] = sizes("table", cells[0])[0]!;
  canvas.selectCells({ tableId: "table", anchor: cells[1]!, focus: cells[1]! });
  press({ key: "<", mod: true, shift: true });
  expect(sizes("table", cells[0])[0]![0]).toBe(size);
  expect(sizes("table", cells[1])[0]![0]).toBeLessThan(size!);
});

it("leaves the order alone while text is edited, and changes the size of the text there", () => {
  const { canvas, root, press, order, sizes } = mount();
  canvas.startEditing("text");
  const text = root.querySelector('[contenteditable="true"]')!;
  getSelection()!.selectAllChildren(text);
  document.dispatchEvent(new Event("selectionchange"));
  press({ key: "]", mod: true }, text);
  expect(order()).toBe("text a b table");
  press({ key: ">", mod: true, shift: true }, text);
  expect(sizes("text")[0]!.slice(0, 2)).toEqual([3200, 1200]);
  expect(canvas.state.mode.kind).toBe("text");
});
