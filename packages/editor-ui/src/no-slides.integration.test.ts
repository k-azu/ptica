// @vitest-environment happy-dom
import { createEmptyDeck } from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});

it("offers to add a slide while the document has none, also after an undo", () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: createEmptyDeck() });
  const page = root.querySelector<HTMLElement>(".pg-workspace > .pg-page-message")!;
  expect(page.hidden).toBe(false);
  expect(page.textContent).toBe("まだスライドがありませんスライドを追加");
  page.querySelector("button")!.click();
  expect(ui.canvas.editor.deck.slides).toHaveLength(1);
  expect(page.hidden).toBe(true);
  expect(root.querySelector(".pg-canvas-area")!.contains(document.activeElement)).toBe(true);
  ui.canvas.undo();
  expect(page.hidden).toBe(false);
});

it("has one main button on the screen, with and without slides", () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, { deck: createEmptyDeck() });
  const main = () =>
    [...root.querySelectorAll<HTMLElement>(".pg-primary")].filter((node) => !node.closest("[hidden]")).map((node) => node.textContent);
  expect(main()).toEqual(["スライドを追加"]);
  root.querySelector<HTMLElement>(".pg-page-message button")!.click();
  expect(main()).toEqual(["発表"]);
  ui.canvas.undo();
  expect(main()).toEqual(["スライドを追加"]);
});
