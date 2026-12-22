// @vitest-environment happy-dom

import { readFileSync } from "node:fs";
import { createDocumentEditor, SlideCanvas } from "@ptica/canvas";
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
import { createProposalSession } from "@ptica/llm-tools";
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

function setup() {
  const root = document.createElement("div");
  document.body.append(root);
  const proposals = createProposalSession();
  canvas = new SlideCanvas(root, { editor: createDocumentEditor(deckWith("s"), { document, createEditor: proposals.createEditor }) });
  proposals.attach(canvas);
  return { canvas, proposals };
}

function propose(proposals: ReturnType<typeof setup>["proposals"], version: number) {
  proposals.tools.execute("read_deck", {});
  const result = proposals.tools.execute("propose_edits", {
    baseVersion: version,
    label: "提案",
    edits: [{ type: "addSlide", id: "added" }],
  });
  expect(result.isError).toBe(false);
  return proposals.tools.pending()[0]!.id;
}

it("shows and applies a proposal on a canvas without the standard UI", () => {
  const { canvas, proposals } = setup();
  const id = propose(proposals, canvas.editor.version);
  expect(canvas.previewId).toBe(id);
  expect(canvas.editor.deck.slides).toHaveLength(1);
  expect(proposals.accept(id).ok).toBe(true);
  expect(canvas.previewId).toBeNull();
  expect(canvas.editor.deck.slides).toHaveLength(2);
  expect(canvas.editor.undo()?.ok).toBe(true);
  expect(canvas.editor.deck.slides).toHaveLength(1);
});

it("sends a proposal back without changing the document and shows the document again", () => {
  const { canvas, proposals } = setup();
  const before = canvas.editor.deck;
  const id = propose(proposals, canvas.editor.version);
  proposals.reject(id);
  expect(canvas.previewId).toBeNull();
  expect(canvas.editor.deck).toBe(before);
  expect(proposals.tools.pending()).toEqual([]);
});

it("別の経路で確定した提案の表示を残さない", () => {
  const { canvas, proposals } = setup();
  const id = propose(proposals, canvas.editor.version);
  expect(proposals.tools.accept(id).ok).toBe(true);
  expect(canvas.previewId).toBeNull();
});

it("moves the tools to the new Editor when the document is replaced, and withdraws the pending proposals", () => {
  const { canvas, proposals } = setup();
  const previous = proposals.tools;
  propose(proposals, canvas.editor.version);
  canvas.setDocument(createDocumentEditor(deckWith("next"), { document, createEditor: proposals.createEditor }), {});
  expect(canvas.previewId).toBeNull();
  expect(proposals.tools).not.toBe(previous);
  expect(proposals.tools.pending()).toEqual([]);
  const read = JSON.parse(proposals.tools.execute("read_deck", {}).content) as { slides: { id: string }[] };
  expect(read.slides.map((slide) => slide.id)).toEqual(["next"]);
});

it("CanvasはEditorを作らず、渡された文書と画像の置き場を使う", () => {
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

it("CanvasはLLMのパッケージに依存しない", () => {
  const manifest = JSON.parse(readFileSync("packages/canvas/package.json", "utf8")) as { dependencies: Record<string, string> };
  expect(Object.keys(manifest.dependencies)).not.toContain("@ptica/llm-tools");
});
