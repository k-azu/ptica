import { saveDocument } from "@ptica/extension-office/document";
import { createDeck } from "@ptica/extension-office/model";
import { expect, it, vi } from "vitest";
import { loadDocumentSource } from "./document-source.ts";
import { encodeProject } from "./project.ts";

it("別のJSON文書の相対画像を解決し、元ファイルへの書き込みを必要としない", async () => {
  const deck = createDeck();
  deck.assets = [{ id: "logo", kind: "image", uri: "asset:logo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  const bytes = new Uint8Array([1, 2, 3]);
  const path = `assets/${"a".repeat(64)}.bin`;
  const read = vi.fn(async () => bytes);
  const data = await loadDocumentSource("design.ptica.json", new TextEncoder().encode(encodeProject(deck, { logo: path })), read);
  expect(read).toHaveBeenCalledWith(path);
  expect(data).toEqual({ deck, images: { logo: bytes } });
  read.mockClear();
  await loadDocumentSource("old.ptica.json", new TextEncoder().encode(encodeProject(deck)), read);
  expect(read).toHaveBeenCalledWith("assets/logo.bin");
  read.mockClear();
  expect(await loadDocumentSource("design.ptica", saveDocument(deck, { logo: bytes }), read)).toEqual(data);
  expect(read).not.toHaveBeenCalled();
});

it("takes documents whose extensions have other letter cases", async () => {
  const deck = createDeck();
  const read = vi.fn(async () => new Uint8Array());
  expect((await loadDocumentSource("Design.PTICA", saveDocument(deck, {}), read)).deck).toEqual(deck);
  expect((await loadDocumentSource("Design.PTICA.JSON", new TextEncoder().encode(encodeProject(deck)), read)).deck).toEqual(deck);
});

it("不正な外部画像パス・欠落した画像・別形式は取り込まない", async () => {
  const deck = createDeck();
  const read = vi.fn(async () => new Uint8Array());
  await expect(
    loadDocumentSource("design.ptica.json", new TextEncoder().encode(encodeProject(deck, { logo: "../secret" })), read),
  ).rejects.toThrow("Invalid image file reference");
  expect(read).not.toHaveBeenCalled();
  deck.assets = [{ id: "logo", kind: "image", uri: "asset:logo", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 }];
  await expect(loadDocumentSource("design.ptica.json", new TextEncoder().encode(encodeProject(deck)), read)).rejects.toThrow("Image data");
  await expect(loadDocumentSource("other.pptx", new Uint8Array(), read)).rejects.toThrow("Select a .ptica");
});
