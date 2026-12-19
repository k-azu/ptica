import {
  createEmptyDeck,
  createFrame,
  createImage,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  pageNumberElement,
  setPageNumbering,
} from "@ptica/extension-office/model";
import { createSlideView } from "@ptica/renderer";
import { Window } from "happy-dom";
import { expect, it } from "vitest";

it("40枚の並べ替えで本文と画像のDOMを保持し、番号だけ更新する。非表示は描画しない", () => {
  const deck = createEmptyDeck();
  deck.assets = [{ id: "photo", kind: "image", uri: "photo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  deck.slides = Array.from({ length: 40 }, (_, i) =>
    createSlide(`s${i}`, [
      createTextBox(`text${i}`, createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("本文")])])),
      createImage(`image${i}`, "photo", createFrame(0, 500000, 1000000, 500000)),
    ]),
  );
  const e = new Editor(deck);
  expect(e.transact({ operations: setPageNumbering(e.deck, { enabled: true }) }).ok).toBe(true);
  const doc = new Window().document as unknown as Document;
  const view = createSlideView({ document: doc });
  view.update(e.deck, e.deck.slides[0]!);
  const text = view.element.querySelector('[data-element-id="text0"]');
  const image = view.element.querySelector('[data-element-id="image0"]');
  const id = pageNumberElement(e.deck.slides[0]!)!.id;
  expect(view.element.querySelector(`[data-element-id="${id}"]`)!.textContent!.replaceAll("\u200b", "")).toBe("1");
  expect(e.transact({ operations: [{ type: "moveSlide", slideId: "s0", index: 39 }] }).ok).toBe(true);
  view.update(e.deck, e.deck.slides[39]!);
  expect(view.element.querySelector('[data-element-id="text0"]')).toBe(text);
  expect(view.element.querySelector('[data-element-id="image0"]')).toBe(image);
  expect(view.element.querySelector(`[data-element-id="${id}"]`)!.textContent!.replaceAll("\u200b", "")).toBe("40");
  expect(e.transact({ operations: setPageNumbering(e.deck, { enabled: false }) }).ok).toBe(true);
  view.update(e.deck, e.deck.slides[39]!);
  expect(view.element.querySelector(`[data-element-id="${id}"]`)).toBeNull();
  expect(view.element.querySelector('[data-element-id="text0"]')).toBe(text);
  expect(e.undo()?.ok).toBe(true);
  view.update(e.deck, e.deck.slides[39]!);
  expect(view.element.querySelector(`[data-element-id="${id}"]`)!.textContent!.replaceAll("\u200b", "")).toBe("40");
});
