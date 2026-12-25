// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";
import type { ViewStorage } from "./view-storage.ts";

const storage = (): ViewStorage => {
  const kept = new Map<string, string>();
  return { getItem: (key) => kept.get(key) ?? null, setItem: (key, value) => void kept.set(key, value) };
};
let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

/** Opens a document in a page of its own, as after it was closed. */
function open(viewStorage: ViewStorage, documentViewStorage: ViewStorage, slides = ["a", "b", "c", "d"]): void {
  ui?.dispose();
  const root = document.createElement("div");
  document.body.replaceChildren(root);
  const deck = createEmptyDeck();
  deck.slides.push(...slides.map((id) => createSlide(id)));
  ui = new StandardEditor(root, { deck, fitToViewport: true, viewStorage, documentViewStorage });
}
const control = <T extends HTMLElement>(selector: string) => document.querySelector<T>(selector)!;
const tab = () => control('[role="tab"][aria-selected="true"]').textContent;
const panels = () => [control(".ptica-editor").dataset.slidesCollapsed, control(".ptica-editor").dataset.inspectorCollapsed];
const place = () => {
  const { slideId, view } = ui!.canvas.state;
  return [slideId, view.fit ?? view.zoom, tab(), ...panels()];
};

it("opens a document again where the person was, and another one at its start", () => {
  const all = storage(),
    first = storage(),
    second = storage();
  open(all, first);
  expect(place()).toEqual(["a", "fit", "デザイン", "false", "false"]);
  ui!.canvas.selectSlide(2);
  ui!.canvas.view.setZoom(1.5);
  [...document.querySelectorAll<HTMLElement>('[role="tab"]')].find((node) => node.textContent === "ノート")!.click();
  control(".pg-slides-toggle").click();

  // The panels that the person closed stay closed for the next document too.
  open(all, second);
  expect(place()).toEqual(["a", "fit", "デザイン", "true", "false"]);
  control(".pg-slides-toggle").click();
  control(".pg-panel-toggle").click();

  open(all, first);
  expect(place()).toEqual(["c", 1.5, "ノート", "true", "false"]);
  open(all, second);
  expect(place()).toEqual(["a", "fit", "デザイン", "false", "true"]);
});

it("opens beside where the slide was when the slide is gone, and ignores what it cannot read", () => {
  const own = storage();
  open(storage(), own);
  ui!.canvas.selectSlide(3);
  open(storage(), own, ["a", "b", "c"]);
  expect(ui!.canvas.state.slideId).toBe("c");
  open(storage(), own, []);
  expect(ui!.canvas.state.slideId).toBeNull();
  own.setItem("ptica.place", JSON.stringify({ slide: 1, index: -4.5, zoom: "wide", tab: "none" }));
  open(storage(), own);
  expect(place()).toEqual(["a", "fit", "デザイン", "false", "false"]);
});

it("keeps the zoom that follows the view, and not the size that it gave", () => {
  const own = storage();
  open(storage(), own);
  ui!.canvas.view.setZoom(2);
  ui!.canvas.view.setZoom("fit-width");
  open(storage(), own);
  expect(ui!.canvas.state.view.fit).toBe("fit-width");
});
