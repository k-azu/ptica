import { type Deck, EMU_PER_POINT, OperationError } from "@ptica/core/app-api";
import { prepareStaticRender, renderPreparedSlideCanvas } from "./export.ts";
import { collectPdfContent } from "./pdf-text.ts";
import { type PdfPage, writePdf } from "./pdf-writer.ts";
import type { RenderOptions } from "./render.ts";

/** ブラウザの描画を可逆圧縮したページ画像に、検索できる透明な文字とリンクを重ねて出力する。ノートは含めない。 */
export async function exportPdf(deck: Deck, options: RenderOptions & { includeHidden?: boolean } = {}): Promise<Uint8Array> {
  // 発表で飛ばすスライドは、配布用のPDFにも既定で含めない。
  const slideIds = deck.slides.filter((slide) => options.includeHidden || !slide.hidden).map((slide) => slide.id);
  if (!slideIds.length) throw new OperationError("not-found", "No slides to export to PDF.");
  // セクション・ページ番号・独自要素の参照解決には元の文書全体を使う。
  const prepared = await prepareStaticRender(deck, options, slideIds);
  deck = prepared.deck;
  options = prepared.options;
  const width = deck.slideSize.cx / EMU_PER_POINT,
    height = deck.slideSize.cy / EMU_PER_POINT;
  const pages: PdfPage[] = [];
  for (const slideId of slideIds) {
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
    pages.push({ image: { width: canvas.width, height: canvas.height, data }, ...content });
  }
  return writePdf({ width, height }, pages);
}
