// @vitest-environment happy-dom
// The search looks through the text of slides only, so it and a layout or a master never show at once.
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  Editor,
  type SlideElement,
} from "@ptica/core/engine";
import { afterEach, beforeEach, expect, it } from "vitest";
import { type CanvasChange, type CanvasMessage, SlideCanvas } from "./index.ts";

const box = (id: string, text: string) =>
  createShape(id, "rect", createFrame(0, 0, 1000000, 1000000), {
    text: createTextBody([createParagraph(text ? [createTextRun(text)] : [])]),
  });
const title = (id: string, text: string, sourceId?: string): SlideElement => ({
  ...box(id, text),
  placeholder: { kind: "title", ...(sourceId && { sourceId }) },
});

let canvas: SlideCanvas;
let messages: CanvasMessage[];
let changes: CanvasChange[];
beforeEach(() => {
  const deck = createEmptyDeck();
  const background = { kind: "none" } as const;
  deck.masters = [{ id: "master", name: "M", background, theme: deck.theme, elements: [box("logo", "word of the master")] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "L", background, elements: [title("prompt", "word to write")] }];
  deck.slides = ["one", "two", "three"].map((id) => ({
    ...createSlide(id, [title(`${id}-title`, "", "prompt"), box(`${id}-box`, "word")]),
    masterLayoutId: "layout",
  }));
  const root = document.body.appendChild(document.createElement("div"));
  messages = [];
  changes = [];
  canvas = new SlideCanvas(root, { editor: new Editor(deck), onMessage: (message) => messages.push(message) });
  canvas.subscribe((change) => changes.push(change));
  canvas.selectSlide(1);
});
afterEach(() => {
  canvas.dispose();
  document.body.replaceChildren();
});

const press = (key: string, init: KeyboardEventInit = {}) =>
  document
    .querySelector(".pg-canvas")!
    .dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true, cancelable: true, ...init }));
const label = (name: string) => canvas.find.panel.querySelector<HTMLElement>(`[aria-label="${name}"]`)!;
const count = () => canvas.find.panel.querySelector(".pg-find-count")!.textContent;
const shown = () => ({ slide: canvas.state.slideId, design: canvas.state.design !== null, searching: !canvas.find.panel.hidden });

it.each([
  ["f", false],
  ["h", true],
])("says with Ctrl+%s on a layout that it searches slides, and opens there once the person goes back", (key, replace) => {
  canvas.openDesign("layout");
  canvas.select(["prompt"]);
  press(key);
  expect(shown()).toEqual({ slide: "layout", design: true, searching: false });
  expect(canvas.state.selection).toEqual(["prompt"]);
  expect(messages.map(({ kind, text, action }) => [kind, text, action?.label])).toEqual([
    ["info", "検索できるのは、スライドの文字だけです", "編集に戻って検索"],
  ]);
  messages[0]!.action!.run();
  expect(shown()).toEqual({ slide: "two", design: false, searching: true });
  expect(label("置き換える文字").parentElement!.hidden).toBe(!replace);
});

it("closes when a layout opens, and does not lead away from it", () => {
  canvas.find.open();
  canvas.find.search("word", {});
  canvas.openDesign("layout");
  expect(shown()).toEqual({ slide: "layout", design: true, searching: false });
  expect(changes.findLast(({ kind }) => kind === "find-match")).toMatchObject({ closed: true });
  canvas.closeDesign();
  expect(shown()).toEqual({ slide: "two", design: false, searching: false });
});

it("finds no prompt and nothing of a master, and starts for the panel of a host at the slide from before", () => {
  canvas.openDesign("layout");
  canvas.find.search("word", {});
  expect([count(), canvas.state.slideId]).toEqual(["2 / 3", "two"]);
  canvas.find.search("word to write", {});
  expect(count()).toBe("見つかりません");
});
