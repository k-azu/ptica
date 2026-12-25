// Small pictures of masters and layouts, for the choice of a layout and of the masters of another file.
import type { Deck, ImageAsset } from "@ptica/core/app-api";
import type { SlideView } from "@ptica/renderer/adapter";
import type { RenderSdk } from "@ptica/sdk/render";
import type { Design } from "./design-commands.ts";
import { renderSdkSlide } from "./sdk-document.ts";

/** Draws the pictures, and holds their views until they are released. */
export class LayoutPreviews {
  readonly #sdk: RenderSdk;
  readonly #doc: Document;
  readonly #width: number;
  readonly #views: SlideView[] = [];

  constructor(sdk: RenderSdk, doc: Document, width: number) {
    this.#sdk = sdk;
    this.#doc = doc;
    this.#width = width;
  }

  /** The document is in its stored form, which the SDK gives the form that is drawn. */
  draw(deck: Deck, design: Design, resolveAssetUrl: (asset: ImageAsset, embedded?: boolean) => string): HTMLElement {
    const view = renderSdkSlide(this.#sdk, deck, design.id, {
      document: this.#doc,
      width: this.#width,
      showPlaceholders: true,
      resolveAssetUrl,
    });
    view.element.setAttribute("aria-hidden", "true");
    this.#views.push(view);
    return view.element;
  }

  dispose(): void {
    for (const view of this.#views.splice(0)) view.dispose();
  }
}
