import type { Deck } from "../../packages/extension-office/src/model.ts";
import { bool } from "../../packages/ooxml/src/import/helpers.ts";
import { PptxPackage } from "../../packages/ooxml/src/import/index.ts";

import type { ExternalDeck } from "./external.ts";

type PageMap = Pick<ExternalDeck, "slides"> & Pick<NonNullable<ExternalDeck["publisher"]>, "hiddenSlides" | "pages">;

/** PDFにない非表示スライドだけを除く。ページ対応を順序や見た目の推測でずらさない。 */
export function publicPairPages(bytes: Uint8Array, pair: PageMap): number[] {
  const pkg = new PptxPackage(bytes);
  const hidden = pkg.slides.flatMap((s, i) => (bool(pkg.xml(s.part).attributes.show, true) ? [] : [i + 1]));
  if (pkg.slides.length !== pair.slides || JSON.stringify(hidden) !== JSON.stringify(pair.hiddenSlides))
    throw new Error("PPTXの枚数または非表示スライドが資料の記録と一致しません");
  const pages = pkg.slides.flatMap((_, i) => (hidden.includes(i + 1) ? [] : [i + 1]));
  if (pages.length !== pair.pages) throw new Error("公開PDFとのページ対応数が一致しません");
  return pages;
}

export function selectPublicPairPages(deck: Deck, pages: number[]): Deck {
  // ページ番号は取り込み時に原本の位置で解決済み。番号の再計算や入力の変更はしない。
  return {
    ...deck,
    slides: pages.map((n) => {
      const slide = deck.slides[n - 1];
      if (!slide) throw new Error(`対応するスライドがありません: ${n}`);
      return slide;
    }),
  };
}
