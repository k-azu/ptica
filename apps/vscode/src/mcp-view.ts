// MCPのために拡張ホストが編集画面へ依頼する検査・描画・配置・計測。
// VSCodeのwebviewと評価の頭なしページが同じ関数を使い、評価が製品と同じ計測・描画の結果を測る。
import { resolveOfficeDrawing } from "@ptica/extension-office";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { type Deck, inspectSlide, type Operation, slideTheme } from "@ptica/extension-office/model";
import { deriveTextLayout, measureTextBody, renderSlidePng } from "@ptica/extension-office/renderer";
import type { ProposalPreview } from "@ptica/host-tools";
import { expandLayout, type LayoutCommand } from "@ptica/llm-tools";
import { prepareLayoutImages } from "./mcp-image.ts";

/** 保存用の文書を描画用へ解決し、スライドに効くテーマで文字を測って検査する。 */
export async function inspectView(stored: Deck, slideId: string) {
  await document.fonts.ready;
  const deck = resolveOfficeDrawing(stored);
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new Error(`Slide not found: ${slideId}`);
  const measured = { ...deck, theme: slideTheme(deck, slide) };
  return inspectSlide(deck, slideId, (body, width) => measureTextBody(measured, body, width, { document }));
}

type RenderOptions = Omit<Parameters<typeof renderSlidePng>[2], "document" | "width">;
export async function renderView(stored: Deck, slideId: string, width: number, options: RenderOptions): Promise<Uint8Array> {
  await document.fonts.ready;
  return renderSlidePng(resolveOfficeDrawing(stored), slideId, { ...options, document, width });
}

/** 配置の命令を計測して展開する。SVGは静的な画像だけを取り込み、そのバイト列を返す。 */
export async function layoutView(
  deck: Deck,
  command: LayoutCommand,
  extensions: ExtensionRegistry,
): Promise<{ images: Record<string, Uint8Array>; operations: Operation[] }> {
  await document.fonts.ready;
  const { images, prepareSvg } = await prepareLayoutImages(command, document);
  return {
    images,
    operations: expandLayout(
      deck,
      command,
      (body, width) => measureTextBody(deck, body, width, { document }),
      extensions,
      undefined,
      prepareSvg,
    ),
  };
}

/** 提案の文字量に合わせて自動調整の枠を伸ばす操作。 */
export async function measureView(proposal: ProposalPreview): Promise<Operation[]> {
  if (!proposal.preview) throw new Error("The proposal conflicts with a document change.");
  await document.fonts.ready;
  return deriveTextLayout(proposal.preview, proposal.changes, { document });
}
