// @vitest-environment happy-dom
// The changes that the person has not looked at: the dot of the AI tab, the words on the cards, and what takes them away.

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
  deck.slides = ["s1", "s2", "s3"].map((id) => createSlide(id, [text(`${id}-text`)]));
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, deck);
});
afterEach(() => {
  app.ui.dispose();
  document.body.replaceChildren();
});

const notes = (slideId: string, text = "ノート") => ({ type: "setSpeakerNotes", slideId, text });
const theme = (accent1: string) => {
  const { theme } = app.ui.canvas.editor.deck;
  return { type: "setDeckProps", props: { theme: { ...theme, colors: { ...theme.colors, accent1 } } } };
};
const tab = (label: string) => [...root.querySelectorAll<HTMLButtonElement>(".pg-tab")].find((node) => node.textContent === label)!;
/** The titles of the cards that say まだ見ていない, in the order of the list. */
const unseen = () =>
  [...root.querySelectorAll<HTMLElement>(".pg-change-card")]
    .filter((card) => card.querySelector(".pg-change-unseen:not([hidden])"))
    .map((card) => card.querySelector(".pg-change-title")!.textContent);
const dotted = () => tab("AI").hasAttribute("data-unseen");
async function look(title: string): Promise<void> {
  const cards = [...root.querySelectorAll<HTMLElement>(".pg-change-card")];
  cards
    .find((card) => card.querySelector(".pg-change-title")!.textContent === title)!
    .querySelector("button")!
    .click();
  await app.settle();
}
const back = () => root.querySelector<HTMLButtonElement>(".pg-way-back .pg-primary")!.click();

it("marks the AI tab for a change of the theme, which no slide has a dot for, until the person looks at the change", async () => {
  await app.write([theme("FF0000")], { title: "色を変える" });
  expect(root.querySelector(".pg-thumb[data-unseen]")).toBeNull();
  expect([dotted(), tab("AI").title, unseen()]).toEqual([true, "まだ見ていない変更があります", ["色を変える"]]);
  // Going through the slides does not show it.
  for (const slide of [1, 2, 0]) app.ui.canvas.selectSlide(slide);
  expect([dotted(), unseen()]).toEqual([true, ["色を変える"]]);
  await look("色を変える");
  back();
  expect([dotted(), tab("AI").title, unseen()]).toEqual([false, "", []]);
});

it("says まだ見ていない on the card until the person has seen every slide of the change", async () => {
  await app.write([notes("s1"), notes("s2"), notes("s3")], { title: "ノートを書く" });
  app.ui.canvas.selectSlide(1);
  expect([dotted(), unseen()]).toEqual([true, ["ノートを書く"]]);
  app.ui.canvas.selectSlide(2);
  expect([dotted(), unseen()]).toEqual([false, []]);
});

it("needs no mark for a change of the slide that the person is looking at", async () => {
  await app.write([notes("s1")]);
  expect([dotted(), unseen()]).toEqual([false, []]);
});

it("shows no dot on the tab while it is open, where the cards say it", async () => {
  await app.write([notes("s2")], { title: "二枚目" });
  tab("AI").click();
  expect([dotted(), unseen()]).toEqual([false, ["二枚目"]]);
  tab("デザイン").click();
  expect(dotted()).toBe(true);
});

it("keeps a later change of the same slide marked while the person looks at an earlier one", async () => {
  await app.write([notes("s2")], { title: "先" });
  await app.write([notes("s2", "書き直し")], { title: "後" });
  await look("先");
  // The first card is in view, and it shows the slide as the first change left it.
  expect(unseen()).toEqual(["後"]);
  // What arrives while the comparison lies over the slide on the canvas is not seen either, until that slide shows again.
  await app.write([notes("s1")], { title: "別" });
  expect(unseen()).toEqual(["別", "後"]);
  back();
  expect(unseen()).toEqual(["後"]);
  app.ui.canvas.selectSlide(1);
  expect([dotted(), unseen()]).toEqual([false, []]);
});

it("takes the mark away when the change leaves the document", async () => {
  await app.write([theme("00FF00")], { title: "色を変える" });
  app.ui.canvas.undo();
  await app.settle();
  expect([dotted(), unseen()]).toEqual([false, []]);
});
