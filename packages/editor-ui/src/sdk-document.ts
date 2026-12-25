import type { Deck as StoredDeck } from "@ptica/core";
import type { Deck } from "@ptica/core/app-api";
import type { RenderSdk } from "@ptica/sdk/render";

export function renderSdkSlide(sdk: RenderSdk, deck: Deck, slideId: string, options: Parameters<RenderSdk["renderSlide"]>[2]) {
  return sdk.renderSlide(deck as StoredDeck, slideId, options);
}
