// Small pictures of masters and layouts, for the editor of the masters and for the choice of a layout.
import { createEmptyDeck, createSlide, type Deck, type ImageAsset, type MasterLayout, type SlideMaster } from "@ptica/core/app-api";
import type { SlideView } from "@ptica/renderer/adapter";
import type { RenderSdk } from "@ptica/sdk/render";
import { renderSdkSlide } from "./sdk-document.ts";

export type LayoutSource = SlideMaster | MasterLayout;

/** 編集用の1ページ。親の共通図形は通常スライドと同じ描画経路で選択不可にする。 */
export function sourceDeck(deck: Deck, source: LayoutSource): Deck {
  const master = "masterId" in source ? deck.masters?.find((m) => m.id === source.masterId) : source;
  const projected: Deck = {
    ...createEmptyDeck(),
    slideSize: deck.slideSize,
    theme: master?.theme ?? deck.theme,
    assets: deck.assets,
    pageNumbering: { enabled: true, start: 1 },
    slides: [
      {
        ...createSlide("design"),
        background: source.background,
        elements: source.elements.map((el) => ({ ...el, ...(el.placeholder ? { placeholder: { kind: el.placeholder.kind } } : {}) })),
      },
    ],
  };
  if ("masterId" in source && master && !source.hideMasterGraphics) {
    const { theme: _theme, ...previewMaster } = master;
    projected.masters = [{ ...previewMaster, elements: master.elements.filter((el) => !el.placeholder) }];
    const id = `preview-${crypto.randomUUID()}`;
    projected.masterLayouts = [{ id, masterId: master.id, name: "共通図形の表示", background: source.background, elements: [] }];
    projected.slides[0]!.masterLayoutId = id;
  }
  return projected;
}

/** Draws the pictures, and holds their views until they are released. */
export class LayoutPreviews {
  readonly #sdk: RenderSdk;
  readonly #doc: Document;
  readonly #width: number;
  readonly #views = new Map<Element, SlideView>();

  constructor(sdk: RenderSdk, doc: Document, width: number) {
    this.#sdk = sdk;
    this.#doc = doc;
    this.#width = width;
  }

  // 下書きは保存用の文書。SDKで描画用へ解決してから描く。
  draw(deck: Deck, source: LayoutSource, resolveAssetUrl: (asset: ImageAsset) => string): HTMLElement {
    const projected = sourceDeck(deck, source);
    const view = renderSdkSlide(this.#sdk, projected, projected.slides[0]!.id, {
      document: this.#doc,
      width: this.#width,
      showPlaceholders: true,
      resolveAssetUrl,
    });
    view.element.setAttribute("aria-hidden", "true");
    this.#views.set(view.element, view);
    return view.element;
  }

  /** Releases a picture that is no longer shown. */
  release(node: Element): void {
    this.#views.get(node)?.dispose();
    this.#views.delete(node);
  }

  dispose(): void {
    for (const view of this.#views.values()) view.dispose();
    this.#views.clear();
  }
}
