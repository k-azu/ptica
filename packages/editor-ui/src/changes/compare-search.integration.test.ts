// @vitest-environment happy-dom
// The search and the comparison of a change do not show at once: the comparison ends the search, and keeps it from opening.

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
  const text = createTextBody([createParagraph([createTextRun("今年の計画")])]);
  deck.slides = [createSlide("s1", [createTextBox("title", createFrame(0, 0, 3000000, 600000), text)]), createSlide("s2")];
  deck.slides[0]!.notes = "予算を話す";
  root = document.body.appendChild(document.createElement("div"));
  app = editedByAi(root, deck);
});
afterEach(() => {
  app.ui.dispose();
  document.body.replaceChildren();
});

const find = () => app.ui.canvas.find;
const button = () => root.querySelector<HTMLButtonElement>('button[aria-label="検索と置換"]')!;
const back = () => root.querySelector<HTMLButtonElement>(".pg-way-back .pg-primary")!;
const tab = () => root.querySelector('.pg-tab[aria-selected="true"]')!.textContent;
const pressFind = () =>
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true, cancelable: true }));

/** Searches, and opens the change of an agent from its notice meanwhile. */
async function search(query: string): Promise<void> {
  await app.write([{ type: "setSpeakerNotes", slideId: "s2", text: "ノート" }]);
  find().open();
  find().search(query, {});
  find().next(1);
  [...root.querySelectorAll<HTMLButtonElement>(".pg-notice button")].find((b) => b.textContent === "確認する")!.click();
  await app.settle();
}

it("ends the search at its match when a comparison opens, and lets it open again after it", async () => {
  await search("計画");
  expect([root.dataset.comparing !== undefined, find().panel.hidden, button().disabled]).toEqual([true, true, true]);
  pressFind();
  button().click();
  find().open();
  expect(find().panel.hidden).toBe(true);
  back().click();
  expect([find().panel.hidden, app.ui.canvas.state.selection]).toEqual([true, ["title"]]);
  pressFind();
  expect(find().panel.hidden).toBe(false);
});

it("gives back the notes that hold the match, and not the AI tab", async () => {
  await search("予算");
  expect(tab()).toBe("AI");
  back().click();
  expect(tab()).toBe("ノート");
});
