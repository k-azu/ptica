// @vitest-environment happy-dom
// The slide list and its markers while a change of an agent is compared: what they say of each slide, and where a press on
// one leads.

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
} from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it } from "vitest";
import { type EditedByAi, editedByAi } from "../../../../tests/fixtures/edited-by-ai.ts";

let root: HTMLElement;
let app: EditedByAi;
beforeEach(() => {
  const deck = createEmptyDeck();
  const text = (id: string) =>
    createTextBox(id, createFrame(0, 0, 3000000, 600000), createTextBody([createParagraph([createTextRun("計画")])]));
  deck.slides = ["s1", "s2", "s3", "s4"].map((id) => createSlide(id, [text(`${id}-text`)]));
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, deck);
});
afterEach(() => {
  app.ui.dispose();
  document.body.replaceChildren();
});

async function look(edits: readonly unknown[]): Promise<void> {
  const id = await app.write(edits);
  root.querySelector<HTMLButtonElement>(`.pg-change-card[data-change="${id}"] button`)!.click();
  await app.settle();
}
const notes = (slideId: string) => ({ type: "setSpeakerNotes", slideId, text: "ノート" });
const thumbs = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-thumb")];
const markers = () => [...root.querySelectorAll<HTMLButtonElement>(".pg-slide-marker")];
const names = (buttons: HTMLElement[]) => buttons.map((button) => button.getAttribute("aria-label"));
const pressKey = (key: string) =>
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true }));
/** What takes the place of the slides, the slide that the list and the comparison show, and the one that is edited. */
const shown = () => ({
  view: root.dataset.comparing === undefined ? "editing" : (root.querySelector<HTMLElement>(".pg-compare-pane")!.dataset.mode ?? "cards"),
  slide: root.querySelector<HTMLElement>('.pg-thumb[aria-current="true"]')?.dataset.slideId,
  edited: app.ui.canvas.state.slideId,
});
const openLarge = () => root.querySelector<HTMLButtonElement>(".pg-compare-open")!.click();

it("says which slides the change left as they were, until the comparison closes", async () => {
  await look([notes("s2"), notes("s4")]);
  // The card of the last slide is not in view yet.
  const expected = ["スライド 1（変更なし）", "スライド 2", "スライド 3（変更なし）", "スライド 4（AI が変更）"];
  expect([names(thumbs()), names(markers())]).toEqual([expected, expected]);
  expect(thumbs().map((thumb) => thumb.hasAttribute("data-unchanged"))).toEqual([true, false, true, false]);
  root.querySelector<HTMLButtonElement>(".pg-way-back .pg-primary")!.click();
  expect(root.querySelectorAll("[data-unchanged]")).toHaveLength(0);
});

it("opens a slide of the change in the view that shows, large or among the cards", async () => {
  await look([notes("s2"), notes("s4")]);
  thumbs()[3]!.click();
  expect(shown()).toEqual({ view: "cards", slide: "s4", edited: "s1" });
  openLarge();
  thumbs()[3]!.click();
  expect(shown()).toEqual({ view: "one", slide: "s4", edited: "s1" });
  markers()[1]!.click();
  expect(shown()).toEqual({ view: "one", slide: "s2", edited: "s1" });
});

it.each([
  ["thumbnail", thumbs],
  ["marker", markers],
] as const)(
  "goes back to editing on an unchanged slide with one press on its %s, from the cards and from the large view",
  async (_, buttons) => {
    await look([notes("s2")]);
    buttons()[2]!.focus();
    buttons()[2]!.click();
    expect(shown()).toEqual({ view: "editing", slide: "s3", edited: "s3" });
    // The person goes on in the list.
    expect(document.activeElement).toBe(buttons()[2]);
    expect(app.ui.canvas.canExecute("edit")).toBe(true);
    await look([notes("s1")]);
    openLarge();
    buttons()[3]!.click();
    expect(shown()).toEqual({ view: "editing", slide: "s4", edited: "s4" });
  },
);

it.each([
  ["thumbnails", thumbs],
  ["markers", markers],
] as const)("moves among the %s with the arrow keys without leaving the comparison, and opens one with Enter", async (_, buttons) => {
  await look([notes("s2"), notes("s4")]);
  buttons()[1]!.focus();
  pressKey("ArrowDown");
  expect(document.activeElement).toBe(buttons()[2]);
  pressKey("ArrowDown");
  expect(document.activeElement).toBe(buttons()[3]);
  expect(shown()).toEqual({ view: "cards", slide: "s2", edited: "s1" });
  // A browser presses the button that has the focus, and the markers take the key themselves.
  if (pressKey("Enter")) (document.activeElement as HTMLButtonElement).click();
  expect(shown()).toEqual({ view: "cards", slide: "s4", edited: "s1" });
});

it("shows a change of the theme on the slide that is pressed, for it reaches every one", async () => {
  const { theme } = app.ui.canvas.editor.deck;
  await look([notes("s2"), { type: "setDeckProps", props: { theme: { ...theme, colors: { ...theme.colors, accent1: "FF0000" } } } }]);
  expect(root.querySelectorAll("[data-unchanged]")).toHaveLength(0);
  const drawn = () =>
    [...root.querySelectorAll<HTMLElement>('.pg-compare-card[data-part="deck"] .cx-slide')].map((slide) => slide.dataset.slideId);
  expect(drawn()).toEqual(["s1", "s1"]);
  thumbs()[2]!.click();
  expect([drawn(), shown()]).toEqual([["s3", "s3"], { view: "cards", slide: "s3", edited: "s1" }]);
  openLarge();
  thumbs()[3]!.click();
  expect(shown()).toEqual({ view: "one", slide: "s4", edited: "s1" });
  expect(root.querySelector(".pg-way-back h3")!.textContent).toBe("スライド4");
  expect(root.querySelector(".pg-compare-one .pg-compare-row")!.textContent).toBe("テーマ配色や書体の変更");
});

it("marks the slide that was pressed where the change shows several on one card", async () => {
  await look([{ type: "moveElement", elementId: "s4-text", slideId: "s2", parentId: null, index: 1 }]);
  expect(root.querySelectorAll(".pg-compare-card")).toHaveLength(1);
  thumbs()[3]!.click();
  expect(shown()).toEqual({ view: "cards", slide: "s4", edited: "s1" });
});
