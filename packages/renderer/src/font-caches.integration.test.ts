// A web font that loads after a slide was drawn changes the width of its characters. Drawing again must measure with
// the loaded font instead of reusing the widths measured with the fallback font.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { renderSlide } from "@ptica/renderer";
import { Window } from "happy-dom";
import { expect, it } from "vitest";

/** A page whose font set can report a load, and whose canvas measures each character as `width` px. */
function page() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const fonts = new EventTarget();
  Object.defineProperty(doc, "fonts", { value: fonts });
  const font = { width: 20 };
  const context = { font: "", fontKerning: "auto", measureText: (text: string) => ({ width: font.width * [...text].length }) };
  Object.defineProperty(win.HTMLCanvasElement.prototype, "getContext", { value: () => context });
  return { doc, fonts, font };
}

it.each(["loadingdone", "loadingerror"])("measures the hanging punctuation again after %s", (event) => {
  const { doc, fonts, font } = page();
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("句読点、文章")])]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 4000000, 1000000), body)]));
  // The space after a hanging mark gives back the width the mark takes from the line.
  const hangWidth = () =>
    renderSlide(deck, deck.slides[0]!, { document: doc }).element.querySelector<HTMLElement>("[data-hang]")!.style.letterSpacing;
  expect(hangWidth()).toBe("20px");
  font.width = 30;
  fonts.dispatchEvent(new Event(event));
  expect(hangWidth()).toBe("30px");
});
