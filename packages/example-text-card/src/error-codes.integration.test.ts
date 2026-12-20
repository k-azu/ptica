// A host branches on the code of an error from the text card: from its command, and from converting it to built-in
// elements.
import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { createTextCard, textCardExtension } from "./index.ts";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const card = () => createTextCard("card", createFrame(0, 0, 3200000, 1800000));

it("names the code of a title change whose card does not exist", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [card()]));
  const editor = new Editor(deck, { extensions: textCardExtension.model });
  expect(editor.command("example.textCard.title", { elementId: "card", text: "Title" }).length).toBeGreaterThan(0);
  expect(() => editor.command("example.textCard.title", { elementId: "missing", text: "Title" })).toThrow(coded("not-found"));
});

it("names the code of a card whose text slot has no place in the built-in elements", () => {
  const deck = createEmptyDeck();
  const element = card();
  deck.slides.push(createSlide("s", [{ ...element, textSlots: { ...element.textSlots, note: element.textSlots!.body! } }]));
  expect(() => textCardExtension.model.toNative(deck)).toThrow(coded("extension-data"));
});
