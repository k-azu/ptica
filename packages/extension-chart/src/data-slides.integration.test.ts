// @vitest-environment happy-dom
// The data of a chart is open under the slide while the person works on the slides in the list.
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, beforeEach, expect, it } from "vitest";
import { nextFrame } from "../../../tests/fixtures/panel.ts";
import { type ChartElement, createChart } from "./index.ts";

let root: HTMLElement, ui: StandardEditor;
beforeEach(async () => {
  const data: ChartElement["data"] = {
    kind: "bar",
    title: "",
    categories: ["1月", "2月"],
    series: [{ name: "売上", values: [10, 20], color: { kind: "theme", value: "accent1" } }],
  };
  const deck = createEmptyDeck();
  deck.slides = [createSlide("a"), createSlide("b", [createChart("c", createFrame(0, 0, 4000000, 3000000), data)]), createSlide("d")];
  root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  ui.canvas.selectSlide(1);
  ui.canvas.select(["c"]);
  await nextFrame();
  root.querySelector<HTMLButtonElement>('.pg-bubble [aria-label="データを編集"]')!.click();
  await nextFrame();
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});
const area = () => document.querySelector<HTMLElement>(".pg-data-area");
const order = () => ui.canvas.editor.deck.slides.map(({ id }) => id);
const firstValue = () => (ui.canvas.editor.deck.slides.find(({ id }) => id === "b")!.elements[0] as ChartElement).data.series[0]!.values[0];
function press(key: string, options: KeyboardEventInit = {}): void {
  const thumb = root.querySelector<HTMLElement>('.pg-thumb[aria-current="true"]')!;
  thumb.focus();
  thumb.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...options }));
}
function type(value: string): void {
  const cell = area()!.querySelectorAll('[role="row"]')[1]!.children[1]!;
  (cell.querySelector("input") ?? cell).dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, cancelable: true, button: 0 }));
  window.dispatchEvent(new PointerEvent("pointerup"));
  const field = area()!.querySelector<HTMLInputElement>("input")!;
  field.value = value;
  field.dispatchEvent(new Event("input", { bubbles: true }));
}

it("stays while its slide moves, and still edits the chart there", () => {
  expect(area()).not.toBeNull();
  press("ArrowUp", { altKey: true });
  expect([order(), area() !== null]).toEqual([["b", "a", "d"], true]);
  type("15");
  press("ArrowDown", { altKey: true });
  expect([order(), firstValue(), area() !== null]).toEqual([["a", "b", "d"], 15, true]);
  // The value that was typed is a step of its own between the two moves.
  ui.canvas.undo();
  ui.canvas.undo();
  expect([order(), firstValue()]).toEqual([["b", "a", "d"], 10]);
});

it.each([
  ["another slide is chosen", () => press("ArrowDown")],
  ["a slide is added", () => press("Enter")],
  ["the slide is duplicated", () => press("d", { ctrlKey: true })],
  ["the slide is deleted", () => press("Delete")],
])("closes when %s, keeps the value that was typed, and changes nothing after that", (_, run) => {
  type("15");
  run();
  expect(area()).toBeNull();
  if (order().includes("b")) expect(firstValue()).toBe(15);
  const { version } = ui.canvas.editor;
  ui.canvas.selectSlide(0);
  expect(ui.canvas.editor.version).toBe(version);
  // The focus is with the slides, and not in the table that is gone.
  expect(document.activeElement?.isConnected).toBe(true);
});
