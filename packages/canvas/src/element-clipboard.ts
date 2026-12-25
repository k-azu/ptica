import { OperationError } from "@ptica/core/app-api";
import {
  applyOperation,
  createEmptyDeck,
  createSlide,
  type Deck,
  linkCopies,
  locateElement,
  pasteElements,
  slideTheme,
} from "@ptica/core/engine";
import { basicDocumentCodec } from "./document-codec.ts";
import { Refusal } from "./failure.ts";

export const ELEMENT_CLIPBOARD = "application/x-ptica-elements";
const PREFIX = "ptica-elements:";
export function encodeElements(deck: Deck, ids: string[], images: Record<string, Uint8Array>, codec = basicDocumentCodec): string {
  const found = ids.length ? locateElement(deck, ids[0]!) : undefined;
  const slide = found && deck.slides[found.slideIndex];
  if (!slide) throw new Refusal("select-elements", "Select the elements to copy.");
  let snapshot: Deck = {
    ...createEmptyDeck(),
    theme: slideTheme(deck, slide),
    slideSize: deck.slideSize,
    slides: [createSlide("clipboard")],
  };
  const copied = pasteElements(snapshot, "clipboard", deck, ids, 0, 0);
  for (const op of copied.operations) snapshot = applyOperation(snapshot, op).deck;
  const copiedImages = Object.fromEntries(Object.entries(copied.assetIds).map(([id, old]) => [id, images[old]!]));
  const data = codec.saveDocument(snapshot, copiedImages);
  let raw = "";
  for (let i = 0; i < data.length; i += 4096) raw += String.fromCharCode(...data.subarray(i, i + 4096));
  return PREFIX + btoa(raw);
}
/** How far a copy goes from what it would cover, in EMU to the right and down. */
export const SHIFT = 180000;
/**
 * Elements from the clipboard for a slide, at their own place, or moved until none of them covers one just like it. With
 * `foreign` they are from another document, and their links to its slides go.
 */
export function decodeElements(
  deck: Deck,
  slideId: string,
  text: string,
  codec = basicDocumentCodec,
  foreign = false,
): ReturnType<typeof pasteElements> & { images: Record<string, Uint8Array> } {
  if (!text.startsWith(PREFIX) || text.length > 140 * 1024 * 1024)
    throw new OperationError("unsupported-format", "The clipboard does not contain Ptica elements.");
  const source = codec.loadDocument(Uint8Array.from(atob(text.slice(PREFIX.length)), (c) => c.charCodeAt(0)));
  const elements = source.deck.slides[0]?.elements ?? [];
  const taken = new Set(
    deck.slides.find(({ id }) => id === slideId)?.elements.map(({ type, frame }) => `${type} ${frame.x} ${frame.y}`) ?? [],
  );
  let offset = 0;
  while (elements.some(({ type, frame }) => taken.has(`${type} ${frame.x + offset} ${frame.y + offset}`))) offset += SHIFT;
  const pasted = pasteElements(
    deck,
    slideId,
    source.deck,
    elements.map((e) => e.id),
    offset,
    offset,
  );
  const operations = foreign ? linkCopies(pasted.operations, () => undefined) : pasted.operations;
  return {
    ...pasted,
    operations,
    images: Object.fromEntries(Object.entries(pasted.assetIds).map(([id, old]) => [id, source.images[old]!])),
  };
}
