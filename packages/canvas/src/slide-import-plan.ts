import { OperationError } from "@ptica/core/app-api";
import { type Deck, importSlides, type Operation, type SlideImportOptions } from "@ptica/core/engine";
import type { CanvasDocumentData } from "./document-codec.ts";

export interface SlideImportPlan {
  readonly operations: Operation[];
  readonly slideIds: string[];
  /** The bytes of the images that the operations add. */
  readonly images: Record<string, Uint8Array>;
  readonly ownDesign: boolean;
}

const sameBytes = (a: Uint8Array | undefined, b: Uint8Array | undefined): boolean =>
  a === b || (a !== undefined && a.length === b?.length && a.every((byte, i) => byte === b[i]));

/** Plans the slides of a source with the bytes of their images. See importSlides. */
export function planSlideImport(
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  source: CanvasDocumentData,
  ids: readonly string[],
  options: Omit<SlideImportOptions, "sameImage">,
): SlideImportPlan {
  const { assetIds, ...plan } = importSlides(deck, source.deck, ids, {
    ...options,
    sameImage: (sourceId, id) => sameBytes(source.images[sourceId], images[id]),
  });
  const added = Object.entries(assetIds).map(([id, original]) => {
    const bytes = source.images[original];
    if (!bytes?.length) throw new OperationError("missing-media", `The source has no image bytes for the asset: ${original}`);
    return [id, bytes.slice()] as const;
  });
  return { ...plan, images: Object.fromEntries(added) };
}
