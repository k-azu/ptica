// @vitest-environment happy-dom
// A web font that loads after the slide list drew its thumbnails changes the width of their characters. The list draws
// them again with the loaded font, as the canvas does, even when the document did not change.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, expect, it, vi } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
  vi.useRealTimers();
});

it("draws the thumbnails again with the widths of a font that finished loading", () => {
  vi.useFakeTimers();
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
  ui = new StandardEditor(root, { deck });
  vi.advanceTimersByTime(0);
  // The space after a hanging mark gives back the width the mark takes from the line.
  const hangWidth = () => root.querySelector<HTMLElement>(".pg-thumb [data-hang]")!.style.letterSpacing;
  expect(hangWidth()).toBe("20px");
  font.width = 30;
  fonts.dispatchEvent(new Event("loadingdone"));
  vi.advanceTimersByTime(150);
  expect(hangWidth()).toBe("30px");
});
