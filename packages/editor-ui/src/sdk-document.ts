import type { Deck as StoredDeck } from "@ptica/core";
import type { Deck, Editor } from "@ptica/extension-office/model";
import type { SlideSdk } from "@ptica/sdk";
import type { RenderSdk } from "@ptica/sdk/render";

/** SDK の構成で、保存用の文書を正本にする Editor を作る。 */
export function createSdkEditor(sdk: SlideSdk, deck: Deck): Editor {
  // The Editor checks the document and its drawing view, so storing does not check them again.
  return sdk.createEditor(sdk.storeDocument(deck, { validate: false }));
}

export function renderSdkSlide(sdk: RenderSdk, deck: Deck, slideId: string, options: Parameters<RenderSdk["renderSlide"]>[2]) {
  return sdk.renderSlide(deck as StoredDeck, slideId, options);
}
