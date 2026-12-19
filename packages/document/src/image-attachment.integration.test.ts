// A file saved while saving still accepted a shape attached to a missing image opens, and its slide stays editable.
import { createEmptyDeck, createFrame, createShape, createSlide, Editor } from "@ptica/core";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { loadDocument, saveDocument } from "./index.ts";

function attachedToMissingImage() {
  const deck = createEmptyDeck();
  const box = createShape("box", "rect", createFrame(0, 0, 1000, 1000), {
    attachedTo: { elementId: "nowhere", region: { x: 0, y: 0, width: 100, height: 100 } },
  });
  deck.slides.push(createSlide("s", [box, createShape("other", "rect", createFrame(2000, 0, 1000, 1000))]));
  return deck;
}

it("refuses to save a shape attached to a missing image", () => {
  expect(() => saveDocument(attachedToMissingImage(), {})).toThrow("Attached image not found");
});

it("opens a file saved with a shape attached to a missing image, without the attachment", () => {
  const archive = zipSync({ "document.json": strToU8(JSON.stringify({ format: "ptica", version: 1, deck: attachedToMissingImage() })) });
  const loaded = loadDocument(archive);
  expect(loaded.deck.slides[0]!.elements[0]).toMatchObject({ id: "box", frame: createFrame(0, 0, 1000, 1000) });
  expect(loaded.deck.slides[0]!.elements[0]).not.toHaveProperty("attachedTo");
  const editor = new Editor(loaded.deck);
  const renamed = editor.transact({ operations: [{ type: "setElementProps", elementId: "other", props: { name: "renamed" } }] });
  expect(renamed.ok ? [] : renamed.errors).toEqual([]);
  expect(loadDocument(saveDocument(editor.deck, loaded.images)).deck).toEqual(editor.deck);
});
