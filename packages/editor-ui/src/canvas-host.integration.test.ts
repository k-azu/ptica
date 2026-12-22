// @vitest-environment happy-dom

import { readFileSync } from "node:fs";
import { SlideCanvas } from "@ptica/canvas";
import { createImageStore } from "@ptica/document";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
} from "@ptica/extension-office/model";
import { afterEach, expect, it } from "vitest";

let canvas: SlideCanvas | undefined;
afterEach(() => {
  canvas?.dispose();
  canvas = undefined;
  document.body.replaceChildren();
});

function deckWith(id: string): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(id, [createTextBox("t", createFrame(0, 0, 3000000, 1000000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  return deck;
}

it("uses the Editor and the image store that the host passes", () => {
  const root = document.createElement("div");
  document.body.append(root);
  const editor = new Editor(deckWith("s"));
  const images = createImageStore();
  canvas = new SlideCanvas(root, { editor, images });
  expect(canvas.editor).toBe(editor);
  expect(canvas.images.store).toBe(images);
  const next = new Editor(deckWith("next"));
  const nextImages = createImageStore({ a: new Uint8Array([1]) });
  canvas.setDocument(next, nextImages);
  expect(canvas.editor).toBe(next);
  expect(canvas.images.store).toBe(nextImages);
  expect(canvas.images.bytes("a")).toEqual(new Uint8Array([1]));
});

it("does not depend on the tools for language models", () => {
  const manifest = JSON.parse(readFileSync("packages/canvas/package.json", "utf8")) as { dependencies: Record<string, string> };
  expect(Object.keys(manifest.dependencies)).not.toContain("@ptica/llm-tools");
});
