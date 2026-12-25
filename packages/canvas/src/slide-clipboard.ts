import { OperationError } from "@ptica/core/app-api";
import { createEmptyDeck, type Deck, surfaceAssetIds } from "@ptica/core/engine";
import { basicDocumentCodec, type CanvasDocumentData } from "./document-codec.ts";
import { Refusal } from "./failure.ts";

export const SLIDE_CLIPBOARD = "application/x-ptica-slides";
export const SLIDE_CLIPBOARD_PREFIX = "ptica-slides:";
const MAX_BYTES = 100 * 1024 * 1024;

export function encodeSlides(deck: Deck, ids: string[], images: Record<string, Uint8Array>, codec = basicDocumentCodec): string {
  const selected = new Set(ids);
  const slides = deck.slides.filter((s) => selected.has(s.id));
  if (!slides.length || slides.length !== selected.size) throw new Refusal("select-slides", "Select the slides to copy.");
  const layouts = (deck.masterLayouts ?? []).filter((l) => slides.some((s) => s.masterLayoutId === l.id));
  const masters = (deck.masters ?? []).filter((m) => layouts.some((l) => l.masterId === m.id));
  const assets = new Set([...slides, ...layouts, ...masters].flatMap((s) => surfaceAssetIds(s)));
  const snapshot: Deck = {
    ...createEmptyDeck(),
    slideSize: deck.slideSize,
    theme: deck.theme,
    ...(deck.strictFirstAndLastChars !== undefined ? { strictFirstAndLastChars: deck.strictFirstAndLastChars } : {}),
    masters,
    masterLayouts: layouts,
    assets: deck.assets.filter((a) => assets.has(a.id)),
    slides,
  };
  const data = codec.saveDocument(snapshot, images, { maxBytes: MAX_BYTES });
  let raw = "";
  for (let i = 0; i < data.length; i += 4096) raw += String.fromCharCode(...data.subarray(i, i + 4096));
  return SLIDE_CLIPBOARD_PREFIX + btoa(raw);
}

/** The document with the slides of the clipboard, and what they need. */
export function decodeSlides(text: string, codec = basicDocumentCodec): CanvasDocumentData {
  if (!text.startsWith(SLIDE_CLIPBOARD_PREFIX) || text.length > Math.ceil(MAX_BYTES / 3) * 4 + SLIDE_CLIPBOARD_PREFIX.length)
    throw new OperationError("unsupported-format", "The clipboard does not contain Ptica slides.");
  const source = codec.loadDocument(
    Uint8Array.from(atob(text.slice(SLIDE_CLIPBOARD_PREFIX.length)), (c) => c.charCodeAt(0)),
    MAX_BYTES,
  );
  if (!source.deck.slides.length) throw new Refusal("no-slides-to-paste", "The clipboard holds no slides.");
  return source;
}
