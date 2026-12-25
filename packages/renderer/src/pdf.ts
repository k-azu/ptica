import { type Deck, EMU_PER_POINT } from "@ptica/core/app-api";
import { outputSlideIds, prepareStaticRender, renderPreparedSlideCanvas, type SlideOutputOptions } from "./export.ts";
import { collectPdfContent } from "./pdf-text.ts";
import { type PdfPage, writePdf } from "./pdf-writer.ts";

/** ブラウザの描画を可逆圧縮したページ画像に、検索できる透明な文字とリンクを重ねて出力する。ノートは含めない。 */
export async function exportPdf(deck: Deck, options: SlideOutputOptions = {}): Promise<Uint8Array> {
  const { onProgress } = options;
  const slideIds = outputSlideIds(deck, options);
  // セクション・ページ番号・独自要素の参照解決には元の文書全体を使う。
  const prepared = await prepareStaticRender(deck, options, slideIds);
  deck = prepared.deck;
  options = prepared.options;
  const width = deck.slideSize.cx / EMU_PER_POINT,
    height = deck.slideSize.cy / EMU_PER_POINT;
  const pages: PdfPage[] = [];
  for (const [index, slideId] of slideIds.entries()) {
    onProgress?.(index + 1, slideIds.length);
    let content: Pick<PdfPage, "text" | "links"> = { text: [], links: [] };
    const canvas = await renderPreparedSlideCanvas(deck, slideId, { ...options, width: options.width ?? 1920 }, (node) => {
      content = collectPdfContent(node, { width, height });
    });
    const ctx = canvas.getContext("2d")!;
    ctx.globalCompositeOperation = "destination-over";
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    const rgba = ctx.getImageData(0, 0, canvas.width, canvas.height).data,
      rgb = new Uint8Array(canvas.width * canvas.height * 3);
    for (let pixel = 0; pixel < rgb.length / 3; pixel++) {
      rgb[pixel * 3] = rgba[pixel * 4]!;
      rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1]!;
      rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2]!;
    }
    const stream = new Blob([rgb]).stream().pipeThrough(new CompressionStream("deflate"));
    const data = new Uint8Array(await new Response(stream).arrayBuffer());
    pages.push({ slideId, image: { width: canvas.width, height: canvas.height, data }, ...content });
  }
  return writePdf({ width, height }, pages);
}
