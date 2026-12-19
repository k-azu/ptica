// A file saved while saving still accepted a shape attached to a missing image opens, and its slide stays editable.
import { createEmptyDeck, createFrame, createShape, createSlide, createTemplateSet, Editor } from "@ptica/core";
import { storeOfficeDocument } from "@ptica/extension-office/document";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { loadDocument, loadTemplateSet, saveDocument, saveTemplateSet } from "./index.ts";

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

it("opens a file saved with a shape attached to a missing image, without the attachment and with a warning", () => {
  const archive = zipSync({ "document.json": strToU8(JSON.stringify({ format: "ptica", version: 1, deck: attachedToMissingImage() })) });
  const loaded = loadDocument(archive);
  expect(loaded.diagnostics).toMatchObject([
    { severity: "warning", code: "invalid-attachment", path: ["slides", 0, "elements", 0, "attachedTo"] },
  ]);
  expect(loaded.deck.slides[0]!.elements[0]).toMatchObject({ id: "box", frame: createFrame(0, 0, 1000, 1000) });
  expect(loaded.deck.slides[0]!.elements[0]).not.toHaveProperty("attachedTo");
  const editor = new Editor(loaded.deck);
  const renamed = editor.transact({ operations: [{ type: "setElementProps", elementId: "other", props: { name: "renamed" } }] });
  expect(renamed.ok ? [] : renamed.errors).toEqual([]);
  expect(loadDocument(saveDocument(editor.deck, loaded.images)).deck).toEqual(editor.deck);
});

it("warns the same way when it opens such a template set", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const template = createTemplateSet(deck, "set", [{ slideId: "s", name: "layout" }]);
  const parts = unzipSync(saveTemplateSet({ ...template, deck: storeOfficeDocument(template.deck) }, {}));
  const manifest = JSON.parse(strFromU8(parts["document.json"]!));
  manifest.deck.slides[0].elements.push(attachedToMissingImage().slides[0]!.elements[0]);
  parts["document.json"] = strToU8(JSON.stringify(manifest));
  const loaded = loadTemplateSet(zipSync(parts));
  expect(loaded.diagnostics).toMatchObject([
    { severity: "warning", code: "invalid-attachment", path: ["slides", 0, "elements", 0, "attachedTo"] },
  ]);
  expect(loaded.template.deck.slides[0]!.elements[0]).not.toHaveProperty("attachedTo");
});
