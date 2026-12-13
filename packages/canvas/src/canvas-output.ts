// Output of the document: PDF, print, slide images, inspection and prepared custom assets. Each output works on the
// document and the images as they were when it started. The renderer resolves images after it waits for fonts and
// decoding, so reading the canvas then would mix in a document opened in the meantime.
import { type Deck, type Editor, type ImageAsset, inspectSlide, type TextBody, type TextExtent } from "@ptica/core/app-api";
import type { ImageStore } from "@ptica/document";
import {
  createPrintDocument,
  exportPdf,
  prepareCustomAssets,
  printDeck,
  type RenderOptions,
  renderSlidePng,
} from "@ptica/renderer/adapter";

/** What an output starts with. */
export interface OutputSource {
  readonly editor: Editor;
  /** The document to draw, with its drawing extensions. */
  readonly deck: Deck;
  readonly images: ImageStore;
  readonly options: RenderOptions;
  readonly document: Document;
}

export interface PrintOptions {
  includeHidden?: boolean;
  title?: string;
}

/** An image of the document as a data URL, which a standalone output can keep. */
export function assetDataUrl(images: ImageStore, asset: ImageAsset): string {
  const data = images[asset.id];
  if (!data) throw new Error(`The document has no image data for asset ${asset.id}.`);
  let binary = "";
  for (const byte of data) binary += String.fromCharCode(byte);
  return `data:${asset.mimeType};base64,${btoa(binary)}`;
}

const standalone = (source: OutputSource) => (asset: ImageAsset) => assetDataUrl(source.images, asset);

export function outputPdf(source: OutputSource, width: number): Promise<Uint8Array> {
  return exportPdf(source.deck, { ...source.options, document: source.document, width, resolveAssetUrl: standalone(source) });
}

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

/** The document with the assets of its custom elements prepared, stored the way its editor stores documents. */
export async function outputPreparedDocument(source: OutputSource) {
  const { editor } = source;
  const prepared = await prepareCustomAssets(source.deck, source.images, source.options);
  return editor.drawing ? { ...prepared, deck: editor.drawing.store(prepared.deck) } : prepared;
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
