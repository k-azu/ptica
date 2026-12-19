// Since schema v9, the strings that reach a PPTX part exclude the characters XML 1.0 cannot represent and lone
// surrogates. packages/ooxml/src/xml-safe-strings.integration.test.ts checks that this covers every such string.

import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  migrateDeck,
  SCHEMA_VERSION,
  validateDeck,
} from "@ptica/core";
import { describe, expect, it } from "vitest";

/** A v8 document with characters that v9 excludes, in document text, metadata and extension data. */
function v8Deck() {
  const deck = createEmptyDeck();
  const box = createTextBox("box", createFrame(0, 0, 1000, 1000), createTextBody([createParagraph([createTextRun("Hi\uD83D")])]), {
    name: "Box\u0001",
    description: "Alt\uDE00 text",
    metadata: { host: { note: "keep\u0001" } },
  });
  deck.slides.push({ ...createSlide("s", [box]), notes: "one\u000Btwo\tthree\nfour\r\n" });
  deck.sections = [{ id: "sec", name: "Part\u0007 1", slideIds: ["s"] }];
  deck.theme = { ...deck.theme, name: "Brand\uFFFF" };
  return { ...deck, schemaVersion: 8 };
}

describe("v9 strings", () => {
  it("migrates the text of a v8 document and keeps metadata", () => {
    const deck = migrateDeck(v8Deck());
    expect(deck.schemaVersion).toBe(SCHEMA_VERSION);
    const slide = deck.slides[0]!;
    const box = slide.elements[0]!;
    expect(box.name).toBe("Box\uFFFD");
    expect(box.description).toBe("Alt\uFFFD text");
    expect(box.type === "shape" && box.text?.paragraphs[0]?.inlines[0]).toMatchObject({ text: "Hi\uFFFD" });
    expect(slide.notes).toBe("one\uFFFDtwo\tthree\nfour\r\n");
    expect(deck.sections?.[0]?.name).toBe("Part\uFFFD 1");
    expect(deck.theme.name).toBe("Brand\uFFFD");
    // Metadata is not written to PPTX as text, so the host's data stays as it was.
    expect(box.metadata).toEqual({ host: { note: "keep\u0001" } });
  });

  // v8 accepted these strings: they meet their length limits, and v8 had no character pattern.
  it("opens a v8 document whose required strings consist of excluded characters", () => {
    const deck = v8Deck();
    deck.sections = [{ id: "sec", name: "\u0001", slideIds: ["s"] }];
    deck.theme.fonts.major.latin = "\u0001";
    const box = deck.slides[0]!.elements[0]!;
    if (box.type !== "shape" || !box.text) throw new Error("The fixture has a text box.");
    const run = createTextRun("Hi");
    box.text.paragraphs[0]!.inlines[0] = { ...run, style: { ...run.style, lang: "e\u0001" } };
    const migrated = migrateDeck(deck);
    expect(migrated.sections?.[0]?.name).toBe("\uFFFD");
    expect(migrated.theme.fonts.major.latin).toBe("\uFFFD");
    const text = migrated.slides[0]!.elements[0]!;
    expect(text.type === "shape" && text.text?.paragraphs[0]?.inlines[0]).toMatchObject({ style: { lang: "e\uFFFD" } });
  });

  it("migrates every text slot of a custom element, whatever its name, and keeps image URIs", () => {
    const deck = v8Deck();
    const slot = () => createTextBody([createParagraph([createTextRun("a\uD800b")])]);
    deck.slides[0]!.elements.push({
      type: "custom",
      id: "card",
      name: "Card",
      role: "none",
      description: "",
      frame: createFrame(0, 0, 1000, 1000),
      extension: "test:slots",
      dataVersion: 1,
      data: { note: "keep\u0001" },
      references: { assets: {}, elements: {} },
      textSlots: { title: slot(), uri: slot(), metadata: slot() },
    });
    deck.assets.push({ id: "img", kind: "image", mimeType: "image/png", uri: "asset:a\u0001", pixelWidth: 1, pixelHeight: 1 });
    const migrated = migrateDeck(deck);
    const card = migrated.slides[0]!.elements[1]!;
    if (card.type !== "custom") throw new Error("The card stays a custom element.");
    for (const name of ["title", "uri", "metadata"])
      expect(card.textSlots?.[name]?.paragraphs[0]?.inlines[0], name).toMatchObject({ text: "a\uFFFDb" });
    expect(card.data).toEqual({ note: "keep\u0001" });
    expect(migrated.assets.find((a) => a.id === "img")?.uri).toBe("asset:a\u0001");
  });

  it.each([".", ".."])("rejects a v8 document with the image ID %j, which cannot name a file", (id) => {
    const deck = v8Deck();
    deck.assets.push({ id, kind: "image", mimeType: "image/png", uri: "asset:x", pixelWidth: 1, pixelHeight: 1 });
    expect(() => migrateDeck(deck)).toThrow(`the image ID "${id}" cannot name a file`);
    expect(validateDeck({ ...deck, schemaVersion: SCHEMA_VERSION }).some((d) => d.severity === "error")).toBe(true);
  });

  it.each([
    ["a control character in a name", { name: "Box\u0001" }],
    ["a lone surrogate in a name", { name: "Box\uD800" }],
    ["a vertical tab in a description", { description: "a\u000Bb" }],
  ])("rejects %s in an edit", (_, props) => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [createTextBox("box", createFrame(0, 0, 1000, 1000), createTextBody([createParagraph([])]))]));
    const editor = new Editor(deck);
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "box", props }] })).toMatchObject({
      ok: false,
      errors: [{ code: "invalid-operation" }],
    });
    expect(editor.deck).toEqual(deck);
  });

  it("accepts tabs, line breaks and characters outside the BMP", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s"));
    const editor = new Editor(deck);
    const result = editor.transact({
      operations: [{ type: "setSlideProps", slideId: "s", props: { notes: "絵文字 😀\tタブ\n改行\r\n" } }],
    });
    expect(result.ok).toBe(true);
  });
});
