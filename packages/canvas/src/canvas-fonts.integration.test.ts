// @vitest-environment happy-dom
// A web font that loads after the canvas drew the slide changes the width of its characters. The canvas draws the slide
// again with the loaded font, even when the document did not change.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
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

it("draws the text again with the widths of a font that finished loading", () => {
  const fonts = new EventTarget();
  Object.defineProperty(document, "fonts", { value: fonts, configurable: true });
  const font = { width: 20 };
  const context = { font: "", fontKerning: "auto", measureText: (text: string) => ({ width: font.width * [...text].length }) };
  Object.defineProperty(HTMLCanvasElement.prototype, "getContext", { value: () => context, configurable: true });
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("句読点、文章")])]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 4000000, 1000000), body)]));
  const root = document.createElement("div");
  document.body.append(root);
  canvases.push(new SlideCanvas(root, { editor: new Editor(deck) }));
  // The space after a hanging mark gives back the width the mark takes from the line.
  const hangWidth = () => root.querySelector<HTMLElement>("[data-hang]")!.style.letterSpacing;
  expect(hangWidth()).toBe("20px");
  font.width = 30;
  fonts.dispatchEvent(new Event("loadingdone"));
  expect(hangWidth()).toBe("30px");
});
