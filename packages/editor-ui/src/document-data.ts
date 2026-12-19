import type { Deck } from "@ptica/core/app-api";

/** A document and its images. The deck may be in the stored or the drawing form. */
export interface DocumentData {
  deck: Deck;
  images: Record<string, Uint8Array>;
}
