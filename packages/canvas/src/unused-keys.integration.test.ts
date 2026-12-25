// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/core/engine";
import { afterEach, expect, it, vi } from "vitest";
import type { KeyPress } from "./key-table.ts";
import { SlideCanvas } from "./slide-canvas.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

function mount() {
  const text = createTextBody([createParagraph([createTextRun("字")])]);
  const deck = createEmptyDeck();
  deck.slides = [
    createSlide("s", [
      createTextBox("text", createFrame(0, 0, 900000, 500000), text),
      createShape("line", "line", createFrame(0, 900000, 900000, 500000)),
    ]),
    createSlide("empty"),
  ];
  const root = document.body.appendChild(document.createElement("div"));
  const onMessage = vi.fn();
  const canvas = new SlideCanvas(root, { editor: new Editor(deck), onMessage });
  canvases.push(canvas);
  return { canvas, slide: root.querySelector(".pg-canvas")!, onMessage };
}
/** Whether the canvas takes a key: it keeps it from VS Code, which gets what reaches the window. */
function takes(target: Element, { key, mod, shift }: KeyPress): boolean {
  let reached = false;
  const listen = () => {
    reached = true;
  };
  window.addEventListener("keydown", listen, { once: true });
  target.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: !!mod, shiftKey: shift === true, bubbles: true, cancelable: true }));
  window.removeEventListener("keydown", listen);
  return !reached;
}

const KEYS: Record<string, KeyPress> = {
  bold: { key: "b", mod: true },
  duplicate: { key: "d", mod: true },
  group: { key: "g", mod: true },
  ungroup: { key: "g", mod: true, shift: true },
  orderForward: { key: "]", mod: true },
  largerText: { key: ">", mod: true, shift: true },
  copyFormat: { key: "c", mod: true, shift: true },
  pasteFormat: { key: "v", mod: true, shift: true },
  delete: { key: "Delete" },
  escape: { key: "Escape" },
};
const taken = (slide: Element) =>
  Object.entries(KEYS)
    .filter(([, press]) => takes(slide, press))
    .map(([name]) => name);

it("leaves the keys that need a selection to VS Code while nothing is selected", () => {
  const { canvas, slide } = mount();
  canvas.select(["text"]);
  canvas.copyFormat();
  canvas.select([]);
  const { deck } = canvas.editor;
  expect(taken(slide)).toEqual([]);
  expect(canvas.editor.deck).toBe(deck);
});

it.each([
  [["text"], ["bold", "duplicate", "orderForward", "largerText", "copyFormat", "pasteFormat", "delete", "escape"]],
  [["line"], ["duplicate", "orderForward", "copyFormat", "pasteFormat", "delete", "escape"]],
  [
    ["text", "line"],
    ["bold", "duplicate", "group", "orderForward", "largerText", "copyFormat", "pasteFormat", "delete", "escape"],
  ],
])("takes the keys that do something with %j, and Ctrl+G with one to say that it cannot group it", (ids, expected) => {
  const { canvas, slide, onMessage } = mount();
  canvas.select(ids);
  canvas.copyFormat();
  const used = Object.entries(KEYS).filter(([, press]) => {
    canvas.select(ids);
    const { deck } = canvas.editor;
    const took = takes(slide, press);
    if (canvas.editor.deck !== deck) canvas.undo();
    return took;
  });
  if (ids.length === 1) {
    expect(onMessage).toHaveBeenCalledOnce();
    expect(onMessage).toHaveBeenCalledWith(expect.objectContaining({ kind: "error", text: expect.stringContaining("グループ化") }));
  } else expect(onMessage).not.toHaveBeenCalled();
  expect(new Set(used.map(([name]) => name))).toEqual(new Set([...expected, "group"]));
});
