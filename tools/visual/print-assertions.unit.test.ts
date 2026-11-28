import { PNG } from "pngjs";
import { describe, expect, it } from "vitest";
import type { PdfTextItem } from "./compare.ts";
import { assertPrintedPages } from "./print-assertions.ts";

const size = { width: 8, height: 4 };
function raster(width = size.width, height = size.height, changedPixel?: number): string {
  const png = new PNG({ width, height });
  png.data.fill(255);
  // 両端を残した内部のずれ・欠けも再現できるよう、3画素の図形を作る。
  for (const pixel of [9, 10, 11]) png.data.set([0, 0, 0, 255], pixel * 4);
  if (changedPixel !== undefined) png.data.set([255, 255, 255, 255], changedPixel * 4);
  return `data:image/png;base64,${PNG.sync.write(png).toString("base64")}`;
}
const png = raster();
function page(texts: string[], image = png, origin = 0) {
  let x = origin;
  const items: PdfTextItem[] = texts.map((text) => {
    const item = { text, x, y: 2, width: text.length, height: 1 };
    x += item.width;
    return item;
  });
  return { items, png: image };
}
const text = "Bottom of first page";
const screen = [page([text])];

describe("印刷PDFと同じ環境の画面PDFの比較", () => {
  it.each([
    ["一つの断片", [text]],
    ["空白と合字部分が独立", ["Bottom of", " ", "fi", "rst page"]],
    ["一文字ずつ", [...text]],
  ])("断片の分かれ方に依存しない: %s", (_name, fragments) => {
    expect(() => assertPrintedPages([page(fragments)], screen, [text], size)).not.toThrow();
  });

  it("環境ごとの字幅や位置を固定値と比較しない", () => {
    const reference = [page([text], png, 100)];
    expect(() => assertPrintedPages([page(["Bottom of ", "first page"], png, 100)], reference, [text], size)).not.toThrow();
  });

  it.each([
    ["空白の欠落", "Bottom offirst page"],
    ["空白の追加", "Bottom of  first page"],
    ["文字の欠落", "Bottom of frst page"],
    ["文字の重複", "Bottom of firstt page"],
    ["別の文字", "Bottom of First page"],
    ["非表示ページの本文の混入", `${text}Hidden page`],
  ])("画素が一致していても本文の違いを検出する: %s", (_name, wrong) => {
    expect(() => assertPrintedPages([page([wrong])], screen, [text], size)).toThrow(/本文/);
  });

  it("画面と印刷で同じ本文が欠けても元の文書との照合で検出する", () => {
    const wrong = [page(["Bottom of page"])];
    expect(() => assertPrintedPages(wrong, wrong, [text], size)).toThrow(/本文/);
    expect(() => assertPrintedPages(screen, wrong, [text], size)).toThrow(/画面.*本文/);
  });

  it("空白ページの追加・ページの欠落・ページ間の本文の移動を検出する", () => {
    expect(() => assertPrintedPages([...screen, page([])], screen, [text], size)).toThrow(/1枚1ページ/);
    expect(() => assertPrintedPages([], screen, [text], size)).toThrow(/1枚1ページ/);
    expect(() => assertPrintedPages(screen, [], [text], size)).toThrow(/1枚1ページ/);
    const reference = [page(["First page"]), page([text])];
    const moved = [page(["First pageBottom of "]), page(["first page"])];
    expect(() => assertPrintedPages(moved, reference, ["First page", text], size)).toThrow(/本文/);
  });

  it("用紙の幅と高さを検査する", () => {
    for (const image of [raster(9, 4), raster(8, 5)]) {
      expect(() => assertPrintedPages([page([text], image)], screen, [text], size)).toThrow(/用紙/);
      expect(() => assertPrintedPages(screen, [page([text], image)], [text], size)).toThrow(/用紙/);
    }
  });

  it("抽出本文と座標が同じでも、外接矩形の内部の1画素の欠けを検出する", () => {
    expect(() => assertPrintedPages([page([text], raster(8, 4, 10))], screen, [text], size)).toThrow(/全画素/);
  });
});
