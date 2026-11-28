import assert from "node:assert/strict";
import { PNG } from "pngjs";
import type { PdfTextItem } from "./compare.ts";

interface PdfPage {
  png: string;
  items: PdfTextItem[];
}

/** 同じブラウザ・フォント・解像度で作った画面描画と印刷を比較する。 */
export function assertPrintedPages(
  printed: PdfPage[],
  screen: PdfPage[],
  expectedTexts: string[],
  size: { width: number; height: number },
): void {
  for (const [name, pages] of [
    ["印刷", printed],
    ["画面", screen],
  ] as const) {
    assert.equal(pages.length, expectedTexts.length, `${name}: 表示するスライドだけを1枚1ページにする`);
    for (const [i, page] of pages.entries()) {
      // PDFの断片境界は文章の区切りではない。空白も含め、元の本文をそのまま照合する。
      assert.equal(page.items.map((item) => item.text).join(""), expectedTexts[i], `${name} ${i + 1}ページ: 本文を欠落・混入させない`);
    }
  }
  for (const [i, page] of printed.entries()) {
    const actual = PNG.sync.read(Buffer.from(page.png.split(",")[1]!, "base64"));
    const expected = PNG.sync.read(Buffer.from(screen[i]!.png.split(",")[1]!, "base64"));
    for (const png of [actual, expected]) {
      assert.equal(png.width, size.width, `${i + 1}ページ: 用紙の幅をスライドに合わせる`);
      assert.equal(png.height, size.height, `${i + 1}ページ: 用紙の高さをスライドに合わせる`);
    }
    // 保存済み画像や断片ごとの座標を基準にせず、同じ環境の描画を比較する。
    // 行の外接矩形だけでは見逃す、行内のずれやクリッピングも検出する。
    assert.ok(actual.data.equals(expected.data), `${i + 1}ページ: 画面と印刷の全画素が一致する`);
  }
}
