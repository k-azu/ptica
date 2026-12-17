import type { Deck as BasicDeck } from "@ptica/core";
import * as archive from "@ptica/document";
import { type Deck, type TemplateSet, validateDeck } from "./app-api.ts";
import { resolveOfficeDrawing, storeOfficeDrawing } from "./drawing.ts";

export { createImageStore, DEFAULT_MAX_DOCUMENT_BYTES, type ImageStore, type SaveDocumentOptions } from "@ptica/document";
export interface DocumentData {
  deck: Deck;
  images: Record<string, Uint8Array>;
}
export interface TemplateSetData {
  template: TemplateSet;
  images: Record<string, Uint8Array>;
}
function checked(deck: Deck): Deck {
  const error = validateDeck(deck).find((d) => d.severity === "error");
  if (error) throw new Error(`${error.path.join(".")}: ${error.message}`);
  return deck;
}
export function storeOfficeDocument(deck: Deck): BasicDeck {
  const view = resolveOfficeDrawing(deck),
    canonical = storeOfficeDrawing(view);
  if (view !== canonical) checked(view);
  return canonical;
}
export function resolveOfficeDocument(deck: Deck): Deck {
  const view = resolveOfficeDrawing(deck);
  return view === deck ? view : checked(view);
}
export function saveDocument(deck: Deck, images: Readonly<Record<string, Uint8Array>>, options?: archive.SaveDocumentOptions) {
  return archive.saveDocument(storeOfficeDocument(deck), images, options);
}
export function loadDocument(bytes: Uint8Array, maxBytes?: number): DocumentData {
  const { deck, images } = archive.loadDocument(bytes, maxBytes);
  return { deck: resolveOfficeDocument(deck), images };
}
export function saveTemplateSet(
  template: TemplateSet,
  images: Readonly<Record<string, Uint8Array>>,
  options?: archive.SaveDocumentOptions,
) {
  return archive.saveTemplateSet({ ...template, deck: storeOfficeDocument(template.deck) }, images, options);
}
export function loadTemplateSet(bytes: Uint8Array, maxBytes?: number): TemplateSetData {
  const { template, images } = archive.loadTemplateSet(bytes, maxBytes);
  return { template: { ...template, deck: resolveOfficeDocument(template.deck) }, images };
}
export function saveSlideTemplate(deck: Deck, id: string, images: Readonly<Record<string, Uint8Array>>) {
  return archive.saveSlideTemplate(storeOfficeDocument(deck), id, images);
}
