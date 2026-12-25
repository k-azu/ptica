// @vitest-environment happy-dom
import { createDeck, createSlide } from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  ui = undefined;
  document.body.replaceChildren();
});

it("adds a slide that is not beside the selected one to the selection and takes it out, with the keys", () => {
  const deck = { ...createDeck(), slides: ["a", "b", "c", "d"].map((id) => createSlide(id, [])) };
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck });
  const slide = (id: string) => root.querySelector<HTMLElement>(`.pg-thumb[data-slide-id="${id}"]`)!;
  const press = (id: string, key: string, init: KeyboardEventInit = {}) => {
    slide(id).focus();
    const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...init });
    slide(id).dispatchEvent(event);
    return event.defaultPrevented;
  };
  const selected = () => [...root.querySelectorAll<HTMLElement>('.pg-thumb[aria-pressed="true"]')].map((node) => node.dataset.slideId);

  expect(press("c", "Enter", { ctrlKey: true })).toBe(true);
  expect(selected()).toEqual(["a", "c"]);
  press("d", "Enter", { ctrlKey: true });
  press("a", "Enter", { ctrlKey: true });
  expect(selected()).toEqual(["c", "d"]);
  // What acts on the selected slides takes both.
  press("d", "Delete");
  expect(ui.canvas.editor.deck.slides.map(({ id }) => id)).toEqual(["a", "b"]);
});
