import type { Deck } from "@ptica/core/app-api";
import type { Deck as StoredDeck } from "@ptica/core/schema";
import { type ImageStore, loadDocument, type SaveDocumentOptions, saveDocument } from "@ptica/document";

export interface CanvasDocumentData {
  deck: Deck;
  images: ImageStore;
}

/** コピーと貼り付けで、編集中の表現と保存形式の間を変換する。 */
export interface CanvasDocumentCodec {
  saveDocument(deck: Deck, images: Readonly<ImageStore>, options?: SaveDocumentOptions): Uint8Array;
  loadDocument(bytes: Uint8Array, maxBytes?: number): CanvasDocumentData;
}

export const basicDocumentCodec: CanvasDocumentCodec = {
  // 基本モデルでは編集中の表現をそのまま保存する。saveDocumentが保存時にスキーマを検証する。
  saveDocument: (deck, images, options) => saveDocument(deck as StoredDeck, images, options),
  loadDocument,
};
