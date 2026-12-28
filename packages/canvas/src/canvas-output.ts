// Output of the document: PDF, print, slide images, inspection and prepared custom assets. Each output works on the
// document and the images as they were when it started. The renderer resolves images after it waits for fonts and
// decoding, so reading the canvas then would mix in a document opened in the meantime.
import { type Deck, type Editor, type ImageAsset, inspectSlide, OperationError, type TextBody, type TextExtent } from "@ptica/core/app-api";
import type { ImageStore } from "@ptica/document";
import {
  createPrintDocument,
  type DrawStaticImages,
  exportPdf,
  prepareCustomAssetSelection,
  printDeck,
  type RenderOptions,
  renderSlidePng,
  renderSlidePngs,
  type SlideOutputOptions,
} from "@ptica/renderer/adapter";
import { imageDataUrl, StaticImageCache } from "@ptica/renderer/engine";

/** What an output starts with. */
export interface OutputSource {
  readonly editor: Editor;
  /** The document to draw, with its drawing extensions. */
  readonly deck: Deck;
  readonly images: ImageStore;
  readonly options: RenderOptions;
  readonly document: Document;
}

// Drawing ahead waits for a second without edits, so that it does not start after each key.
const DRAW_AHEAD_DELAY_MS = 1000;

/**
 * The static images of custom elements that the outputs of a canvas show, such as charts in a PDF or a PPTX. When it
 * draws ahead, it keeps the images and draws the ones that edits need while the user pauses, so that an output draws
 * only the elements changed since.
 */
export class OutputImages {
  readonly #options: () => RenderOptions;
  readonly #cache: StaticImageCache | undefined;
  #timer: ReturnType<typeof setTimeout> | undefined;
  #filling: AbortController | undefined;

  constructor(options: () => RenderOptions, ahead: boolean) {
    this.#options = options;
    this.#cache = ahead ? new StaticImageCache() : undefined;
  }

  readonly draw: DrawStaticImages = (deck, images, ids) =>
    this.#cache
      ? this.#cache.draw(deck, images, this.#options(), ids)
      : prepareCustomAssetSelection(deck, { ...images }, this.#options(), ids);

  /** The document changed: draw ahead once it stays the same for a while. */
  changed(deck: () => Deck): void {
    const cache = this.#cache;
    if (!cache) return;
    this.dispose();
    const filling = new AbortController();
    this.#filling = filling;
    this.#timer = setTimeout(() => {
      cache.fill(deck(), this.#options(), filling.signal).catch((error) => console.error("Cannot draw the static images ahead.", error));
    }, DRAW_AHEAD_DELAY_MS);
  }

  dispose(): void {
    clearTimeout(this.#timer);
    this.#filling?.abort();
  }
}

export interface PrintOptions {
  /** Takes the hidden slides too, which a presentation skips. */
  includeHidden?: boolean;
  title?: string;
}

/** An image of the document as a data URL, which a standalone output can keep. */
export function assetDataUrl(images: ImageStore, asset: ImageAsset): string {
  const data = images[asset.id];
  if (!data) throw new OperationError("missing-media", `The image store has no bytes for the asset: ${asset.id}`);
  return imageDataUrl(asset.mimeType, data);
}

const standalone = (source: OutputSource) => (asset: ImageAsset) => assetDataUrl(source.images, asset);

type OutputChoices = [width: number, onProgress?: SlideOutputOptions["onProgress"], options?: Pick<PrintOptions, "includeHidden">];

const slideOptions = (
  source: OutputSource,
  width: number,
  onProgress: SlideOutputOptions["onProgress"],
  { includeHidden = false }: Pick<PrintOptions, "includeHidden"> = {},
): SlideOutputOptions => ({
  ...source.options,
  document: source.document,
  width,
  resolveAssetUrl: standalone(source),
  includeHidden,
  ...(onProgress && { onProgress }),
});

export const outputPdf = (source: OutputSource, ...choices: OutputChoices): Promise<Uint8Array> =>
  exportPdf(source.deck, slideOptions(source, ...choices));

export const outputSlidePngs = (source: OutputSource, ...choices: OutputChoices) =>
  renderSlidePngs(source.deck, slideOptions(source, ...choices));

export function outputPrintDocument(source: OutputSource, options: PrintOptions): Promise<string> {
  return createPrintDocument(source.deck, {
    ...source.options,
    ...options,
    document: source.document,
    resolveAssetUrl: standalone(source),
  });
}

export function outputPrint(source: OutputSource, options: PrintOptions): Promise<void> {
  return printDeck(source.deck, { ...source.options, ...options, document: source.document, resolveAssetUrl: standalone(source) });
}

export function outputSlidePng(source: OutputSource, slideId: string, width: number): Promise<Uint8Array> {
  return renderSlidePng(source.deck, slideId, { ...source.options, document: source.document, width, resolveAssetUrl: standalone(source) });
}

/** Measures the text and the elements of a slide once the fonts are loaded. The version is the one measured. */
export async function outputSlideInspection(
  source: OutputSource,
  slideId: string,
  measure: (deck: Deck, body: TextBody, width: number) => TextExtent,
) {
  const version = source.editor.version;
  await source.document.fonts.ready;
  return { version, ...inspectSlide(source.deck, slideId, (body, width) => measure(source.deck, body, width)) };
}
