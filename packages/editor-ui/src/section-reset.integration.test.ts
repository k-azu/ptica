// @vitest-environment happy-dom
// Collapsing a section of the slide list belongs to the document on screen. Another document opens with its sections
// expanded, even when its sections have the same IDs, as the sections of imported files do (section-1, section-2, ...).
import { createEmptyDeck, createSlide } from "@ptica/core";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor | undefined;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

function deckWithSections(prefix: string) {
  const deck = createEmptyDeck();
  deck.slides = [0, 1, 2, 3].map((i) => createSlide(`${prefix}${i}`));
  deck.sections = [
    { id: "section-1", name: `${prefix} first`, slideIds: [`${prefix}0`, `${prefix}1`] },
    { id: "section-2", name: `${prefix} second`, slideIds: [`${prefix}2`, `${prefix}3`] },
  ];
  return deck;
}

it("opens another document with its sections expanded", async () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: deckWithSections("a") });
  const toggle = (id: string) => root.querySelector<HTMLButtonElement>(`.pg-section-header[data-section-id="${id}"] .pg-section-toggle`)!;
  const hidden = () =>
    [...root.querySelectorAll<HTMLElement>(".pg-thumb")].filter((thumb) => thumb.hidden).map((thumb) => thumb.dataset.slideId);
  await new Promise((resolve) => setTimeout(resolve, 0));
  toggle("section-1").click();
  expect(toggle("section-1").getAttribute("aria-expanded")).toBe("false");
  expect(hidden()).toEqual(["a0", "a1"]);

  ui.replaceDocument(deckWithSections("b"), {});
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(toggle("section-1").getAttribute("aria-expanded")).toBe("true");
  expect(hidden()).toEqual([]);
});
