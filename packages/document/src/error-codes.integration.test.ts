// A host branches on the code of an error from reading or writing a document file, not on its message. Each error below
// was a plain Error before.
import { createEmptyDeck, createFrame, createImage, createSlide, createTemplateSet, type Deck } from "@ptica/core";
import { loadDocument, loadTemplateSet, saveDocument, saveSlideTemplate, saveTemplateSet } from "@ptica/document";
import { strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });

function sample() {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "image", kind: "image", uri: "asset:image", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  deck.slides.push(createSlide("s", [createImage("picture", "image", createFrame(0, 0, 100, 100))]));
  return { deck, images: { image: new Uint8Array([137, 80, 78, 71]) } };
}
const archive = (parts: Record<string, Uint8Array>) => zipSync(parts, { level: 0 });

it("names the code of a document that saving refuses", () => {
  const { deck, images } = sample();
  expect(() => saveDocument({ ...deck, slides: [{ id: "s" }] } as unknown as Deck, images)).toThrow(coded("invalid-document"));
  expect(() => saveDocument(deck, {})).toThrow(coded("missing-media"));
  expect(() => saveDocument(deck, images, { maxBytes: 100 })).toThrow(coded("limit-exceeded"));
  expect(() => saveSlideTemplate(deck, "missing", images)).toThrow(coded("not-found"));
  // The message keeps its wording, so a host that shows it shows the same text.
  expect(() => saveDocument(deck, {})).toThrow("Missing image data: image");
});

it("names the code of a document with more files than reading accepts", () => {
  const deck = createEmptyDeck();
  const images: Record<string, Uint8Array> = {};
  for (let i = 0; i < 10000; i++) {
    deck.assets.push({ id: `i${i}`, kind: "image", uri: `asset:i${i}`, mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    images[`i${i}`] = new Uint8Array([1]);
  }
  expect(() => saveDocument(deck, images)).toThrow(coded("limit-exceeded"));
});

it("names the code of a file that loading refuses", () => {
  const { deck, images } = sample();
  const parts = unzipSync(saveDocument(deck, images));
  const without = (name: string) => archive(Object.fromEntries(Object.entries(parts).filter(([key]) => key !== name)));
  const manifest = (text: string) => archive({ ...parts, "document.json": strToU8(text) });
  expect(() => loadDocument(saveDocument(deck, images), 10)).toThrow(coded("limit-exceeded"));
  expect(() => loadDocument(new Uint8Array(30))).toThrow(coded("invalid-archive"));
  expect(() => loadDocument(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))).toThrow(coded("unsupported-format"));
  expect(() => loadDocument(archive({ ...parts, "../outside": new Uint8Array([1]) }))).toThrow(coded("invalid-part-path"));
  expect(() => loadDocument(without("document.json"))).toThrow(coded("missing-part"));
  expect(() => loadDocument(without("assets/image"))).toThrow(coded("missing-media"));
  expect(() => loadDocument(manifest("{"))).toThrow(coded("invalid-document"));
  expect(() => loadDocument(manifest(JSON.stringify({ format: "other", version: 1, deck })))).toThrow(coded("unsupported-format"));
});

it("names the code of a template set that loading refuses", () => {
  const { deck, images } = sample();
  // The template holds the one slide of the document, so the document is its stored form.
  const template = { ...createTemplateSet(deck, "Brand", [{ slideId: "s", name: "Picture" }]), deck };
  expect(() => loadTemplateSet(saveDocument(deck, images))).toThrow(coded("missing-part"));
  const parts = unzipSync(saveTemplateSet(template, images));
  parts["template-set.json"] = strToU8("[]");
  expect(() => loadTemplateSet(archive(parts))).toThrow(coded("invalid-template-set"));
});
