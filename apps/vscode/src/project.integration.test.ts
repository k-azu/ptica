import { Editor, moveBy } from "@ptica/core";
import { loadDocument } from "@ptica/document";
import { saveDocument } from "@ptica/extension-office/document";
import { createEmptyDeck, createFrame, createShape, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { decodeProject, encodeProject, projectImages } from "./project.ts";

it("saves and restores shared image files and rejects paths outside the assets folder", () => {
  const deck = createEmptyDeck();
  const files = { sameId: `assets/${"a".repeat(64)}.bin` };
  const text = encodeProject(deck, files);
  expect(projectImages(text)).toEqual(files);
  expect(decodeProject(text)).toEqual(deck);
  expect(projectImages(encodeProject(deck))).toEqual({});
  expect(projectImages(encodeProject(deck))["constructor"]).toBeUndefined();
  expect(projectImages(encodeProject(deck, { constructor: files.sameId }))["constructor"]).toBe(files.sameId);
  for (const path of ["../outside.bin", "file:///outside", "assets/../../outside.bin"])
    expect(() => projectImages(JSON.stringify({ images: { x: path } }))).toThrow();
});

it("stores a star in JSON as in an archive and restores a move made by a basic host", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("a", "star5", createFrame(0, 0, 500000, 500000))]));
  const json = JSON.parse(encodeProject(deck));
  expect(json.deck).toEqual(loadDocument(saveDocument(deck, {})).deck);
  const editor = new Editor(json.deck);
  expect(editor.transact({ operations: moveBy(editor.deck, ["a"], 100, 200) }).ok).toBe(true);
  expect(decodeProject(encodeProject(editor.deck)).slides[0]!.elements[0]).toMatchObject({ geometry: "star5", frame: { x: 100, y: 200 } });
});
