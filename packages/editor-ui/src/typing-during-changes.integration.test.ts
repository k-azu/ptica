// @vitest-environment happy-dom
// The document changes by others, such as an agent, while the person types in a field beside the canvas. The canvas takes
// the change in as an edit or as a new document, and the field keeps what the person has typed.

import { createDocumentEditor } from "@ptica/canvas";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Operation,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { colorPickers, nextFrame as frame, openColorPicker } from "../../../tests/fixtures/panel.ts";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
let root: HTMLElement;
beforeEach(() => {
  const deck = createEmptyDeck();
  const text = createTextBody([createParagraph([createTextRun("Text")])]);
  deck.slides.push(
    createSlide("s1", [
      createTextBox("a", createFrame(0, 0, 3000000, 1000000), text),
      createTextBox("b", createFrame(0, 2000000, 3000000, 1000000), text),
    ]),
    createSlide("s2"),
  );
  root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});

const field = <T extends HTMLElement>(label: string) => root.querySelector<T>(`.pg-inspector [aria-label="${label}"]`)!;
const notesField = () => field<HTMLTextAreaElement>("発表者ノート本文");
const moveOther: Operation = { type: "setElementProps", elementId: "b", props: { frame: createFrame(500000, 2000000, 3000000, 1000000) } };
const setNotes = (notes: string): Operation => ({ type: "setSlideProps", slideId: "s1", props: { notes } });
/** A change of others, as an edit of the same editor or as a new document in its place. */
const change = {
  edit: (operation: Operation) => expect(ui.canvas.editor.transact({ operations: [operation], origin: "external" }).ok).toBe(true),
  document: (operation: Operation) => {
    const { editor } = ui.canvas;
    const next = editor.propose({ baseVersion: editor.version, operations: [operation], origin: "external" }).preview!;
    ui.canvas.setDocument(createDocumentEditor(next, { document }), {}, { preserveView: true });
  },
};
/** Puts text at the caret, as keys do. */
function type(input: HTMLInputElement | HTMLTextAreaElement, text: string): void {
  input.setRangeText(text, input.selectionStart!, input.selectionEnd!, "end");
  input.dispatchEvent(new InputEvent("input", { bubbles: true }));
}

it.each(["edit", "document"] as const)("keeps the notes field, its focus and its caret through a change as a new %s", (as) => {
  const input = notesField();
  input.focus();
  type(input, "Hello");
  input.setSelectionRange(2, 2);
  change[as](moveOther);
  expect(document.activeElement).toBe(notesField());
  type(document.activeElement as HTMLTextAreaElement, "--");
  expect(ui.canvas.editor.deck.slides[0]!.notes).toBe("He--llo");
});

it("shows the notes that others wrote, and those of the slide the person goes to", () => {
  notesField().focus();
  type(notesField(), "Mine");
  change.edit(setNotes("Theirs, which are longer"));
  expect([notesField().value, notesField().selectionStart]).toEqual(["Theirs, which are longer", 4]);
  ui.canvas.selectSlide(1);
  expect(notesField().value).toBe("");
});

it.each(["edit", "document"] as const)("keeps a value being typed in the format panel through a change as a new %s", async (as) => {
  ui.canvas.select(["a"]);
  const size = field<HTMLInputElement>("文字の大きさ(pt)");
  size.focus();
  size.value = "2";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  change[as](moveOther);
  expect(document.activeElement).toBe(size);
  size.value = "21";
  size.dispatchEvent(new Event("input", { bubbles: true }));
  size.dispatchEvent(new Event("change", { bubbles: true }));
  await frame();
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(2100);
});

it("shows a change that waited for a value the person then left as it was", async () => {
  ui.canvas.select(["b"]);
  const size = field<HTMLInputElement>("文字の大きさ(pt)");
  size.focus();
  size.dispatchEvent(new Event("input", { bubbles: true }));
  change.edit(moveOther);
  expect(document.activeElement).toBe(size);
  size.blur();
  await frame();
  expect(Number(field<HTMLInputElement>("位置X(cm)").value)).toBeCloseTo(500000 / 360000, 1);
});

it("draws nothing more once the editor is gone", async () => {
  ui.canvas.select(["b"]);
  const size = field<HTMLInputElement>("文字の大きさ(pt)");
  size.focus();
  size.dispatchEvent(new Event("input", { bubbles: true }));
  change.edit(moveOther);
  size.blur();
  ui.dispose();
  await frame();
  expect(field("文字の大きさ(pt)")).toBe(size);
});

const handles = () => [...root.querySelectorAll<HTMLElement>(".pg-gradient-stop")];
/** Gives the box a gradient of black to white, and opens it with a bar of 100 pixels. */
function gradient(): void {
  const stop = (position: number, value: string) => ({ position, color: { kind: "rgb" as const, value } });
  change.edit({
    type: "setElementProps",
    elementId: "a",
    props: { fill: { kind: "gradient", angle: 0, scaled: false, stops: [stop(0, "000000"), stop(100000, "FFFFFF")] } },
  });
  ui.canvas.select(["a"]);
  openColorPicker(field("塗りの色"));
  root.querySelector(".pg-gradient-track")!.getBoundingClientRect = () => new DOMRect(0, 0, 100, 10);
}
const fill = () => {
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  return element.type === "shape" ? element.fill : undefined;
};

it.each([
  ["before the first move", "edit"],
  ["before the first move", "document"],
  ["during the moves", "edit"],
  ["during the moves", "document"],
] as const)("keeps the drag of a gradient stop through a change %s, as a new %s", async (when, as) => {
  gradient();
  const handle = handles()[0]!;
  handle.setPointerCapture = () => {};
  const pointer = (type: string, clientX: number) =>
    handle.dispatchEvent(new PointerEvent(type, { bubbles: true, button: 0, pointerId: 1, clientX }));
  pointer("pointerdown", 0);
  if (when === "before the first move") change[as](moveOther);
  pointer("pointermove", 20);
  await frame();
  if (when === "during the moves") change[as](moveOther);
  pointer("pointermove", 40);
  pointer("pointerup", 40);
  await frame();
  expect(fill()).toMatchObject({ stops: [{ position: 40000 }, { position: 100000 }] });
  const other = ui.canvas.editor.deck.slides[0]!.elements[1]!;
  expect(other.frame.x).toBe(500000);
});

/** Opens the color popover of a gradient, and in it that of the color of a stop. */
function openStopColor(): void {
  gradient();
  openColorPicker(colorPickers()[0]!.querySelector<HTMLElement>('[aria-label="分岐点の色"]')!);
}

it.each(["edit", "document"] as const)("keeps the color picker open through a change as a new %s", async (as) => {
  openStopColor();
  change[as](moveOther);
  expect(colorPickers()).toHaveLength(2);
  colorPickers()[1]!.querySelector<HTMLElement>('[aria-label="テーマの色 アクセント 1"]')!.click();
  await frame();
  expect(fill()).toMatchObject({ stops: [{ color: { kind: "theme", value: "accent1" } }, { position: 100000 }] });
});

it("closes the color picker when others delete the element it colors", () => {
  openStopColor();
  change.edit({ type: "deleteElement", elementId: "a" });
  expect(colorPickers()).toEqual([]);
  expect(field("塗りの色")).toBeNull();
});

it.each([
  ["another shape", moveOther, "image"],
  ["the text of the bullet", { type: "replaceText", elementId: "a", from: 0, to: 4, paragraphs: [createParagraph([])] }, "none"],
] as const)("applies an image bullet chosen while others changed %s only where the paragraphs are the same", async (_, operation, kind) => {
  ui.canvas.select(["a"]);
  let chooser!: HTMLInputElement;
  vi.spyOn(HTMLInputElement.prototype, "click").mockImplementation(function (this: HTMLInputElement) {
    chooser = this;
  });
  vi.spyOn(HTMLImageElement.prototype, "decode").mockResolvedValue(undefined);
  for (const side of ["naturalWidth", "naturalHeight"] as const) vi.spyOn(HTMLImageElement.prototype, side, "get").mockReturnValue(4);
  [...root.querySelectorAll<HTMLButtonElement>(".pg-properties button")].find((b) => b.textContent === "画像を箇条書きに使う…")!.click();
  change.edit(operation as Operation);
  Object.defineProperty(chooser, "files", { value: [new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], "bullet.png")] });
  chooser.onchange!(new Event("change"));
  await new Promise((resolve) => setTimeout(resolve, 20));
  const element = ui.canvas.editor.deck.slides[0]!.elements[0]!;
  expect(element.type === "shape" && element.text!.paragraphs[0]!.bullet.kind).toBe(kind);
  vi.restoreAllMocks();
});

it("tells that the person is busy while they compose text in a field or drag a slide", () => {
  const busy = () => ui.personBusy;
  expect(busy()).toBe(false);
  notesField().dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
  expect(busy()).toBe(true);
  notesField().dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
  expect(busy()).toBe(false);
  const slide = root.querySelector('.pg-thumb[data-slide-id="s1"]')!;
  // happy-dom's DragEvent has no dataTransfer.
  slide.dispatchEvent(Object.assign(new Event("dragstart", { bubbles: true, cancelable: true }), { dataTransfer: new DataTransfer() }));
  expect(busy()).toBe(true);
  document.dispatchEvent(new Event("dragend", { bubbles: true }));
  expect(busy()).toBe(false);
});
