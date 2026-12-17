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
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./index.ts";

const canvases: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of canvases.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});

/** A canvas on the page. Every canvas shows a copy of the same file, so the element IDs are the same in each. */
function mount() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createShape("shape", "rect", createFrame(0, 0, 1500000, 1000000), {
        fill: {
          kind: "pattern",
          preset: "pct50",
          foreground: { kind: "rgb", value: "FF0000" },
          background: { kind: "rgb", value: "FFFFFF" },
        },
      }),
      createTextBox("text", createFrame(2000000, 0, 2000000, 1000000), createTextBody([createParagraph([createTextRun("hello")])])),
    ]),
  );
  const editor = new Editor(deck);
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor });
  canvases.push(canvas);
  return { editor, root, canvas };
}
const ids = (editor: Editor) => editor.deck.slides[0]!.elements.map((element) => element.id);
const press = (root: Element, key: string) =>
  root.querySelector(".pg-canvas")!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));

it("keeps two canvases on a page apart when their documents use the same element IDs", () => {
  const a = mount();
  const b = mount();
  // A reference such as url(#id) finds the definition of its own canvas.
  const defined = [...document.querySelectorAll("[id]")].map((element) => element.id);
  expect(defined.filter((id) => id.includes("pattern")).length).toBe(2);
  expect(new Set(defined).size).toBe(defined.length);

  a.canvas.select(["text"]);
  b.canvas.select(["shape"]);
  press(a.root, "Delete");
  expect(ids(a.editor)).toEqual(["shape"]);
  expect(ids(b.editor)).toEqual(["shape", "text"]);
  expect(b.canvas.state.selection).toEqual(["shape"]);

  a.canvas.dispose();
  expect(a.root.querySelector(".pg-canvas")).toBeNull();
  press(b.root, "Delete");
  expect(ids(b.editor)).toEqual(["text"]);
  b.canvas.undo();
  expect(ids(b.editor)).toEqual(["shape", "text"]);
  expect(ids(a.editor)).toEqual(["shape"]);
});
