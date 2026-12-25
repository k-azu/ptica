// @vitest-environment happy-dom
// The links on a presented slide, by keyboard.
import { createEmptyDeck, createFrame, createParagraph, createSlide, createTextBody, createTextBox, createTextRun } from "@ptica/core";
import { afterEach, expect, it, vi } from "vitest";
import { type Presentation, present } from "./presentation.ts";

let show: Presentation | undefined;
afterEach(() => {
  show?.close();
  show = undefined;
  vi.restoreAllMocks();
});

function open(presenter = false): HTMLElement {
  const deck = createEmptyDeck();
  const text = (...runs: ReturnType<typeof createTextRun>[]) =>
    createTextBox("text", createFrame(0, 0, 4000000, 1000000), createTextBody([createParagraph(runs)]));
  deck.slides = [
    createSlide("one", [
      text(
        createTextRun("資料", { link: { url: "https://example.com/" } }),
        createTextRun("と"),
        createTextRun("結論", { link: { slideId: "three" } }),
      ),
    ]),
    createSlide("two", [text(createTextRun("次", { link: { url: "https://example.com/next" } }))]),
    createSlide("three", []),
  ];
  show = present(deck, 0, {}, { presenter });
  return show.element;
}
const press = (key: string, init: KeyboardEventInit = {}) =>
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init }));
const focused = () => document.activeElement!.textContent;
const place = () => document.querySelector(".pg-presentation-place")!.textContent;

it("goes to the links of the slide with Tab and follows them with Enter", () => {
  const element = open();
  const opened = vi.spyOn(window, "open").mockReturnValue(null);
  press("Tab");
  expect([document.activeElement!.getAttribute("role"), focused()]).toEqual(["link", "資料"]);
  press("Enter");
  expect(opened).toHaveBeenCalledExactlyOnceWith("https://example.com/", "_blank", expect.any(String));
  expect(place()).toBe("1 / 3");

  press("Tab");
  expect(focused()).toBe("結論");
  // The full screen draws the slide again.
  window.dispatchEvent(new Event("resize"));
  expect(focused()).toBe("結論");
  press("Enter");
  expect(place()).toBe("3 / 3");
  // The link went away with its slide, and the keys stay with the presentation.
  expect(document.activeElement).toBe(element);
  press("ArrowLeft");
  expect(place()).toBe("2 / 3");
});

it("leaves out the links that nobody sees, or that are of the next slide", () => {
  open(true);
  const stops = () => {
    const found = new Set<Element>();
    for (press("Tab"); !found.has(document.activeElement!); press("Tab")) found.add(document.activeElement!);
    return [...found].filter((stop) => stop.getAttribute("role") === "link").map((stop) => stop.textContent);
  };
  expect(stops()).toEqual(["資料", "結論"]);
  press("b");
  expect(stops()).toEqual([]);
});
