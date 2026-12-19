// MCPのために拡張ホストが編集画面へ依頼する検査・描画・配置・計測。
// VSCodeのwebviewと評価の頭なしページが同じ関数を使い、評価が製品と同じ計測・描画の結果を測る。
import type { Deck as StoredDeck } from "@ptica/core";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { type Deck, inspectSlide, type Operation, slideTheme } from "@ptica/extension-office/model";
import type { ProposalPreview } from "@ptica/host-tools";
import { expandLayout, type LayoutCommand } from "@ptica/llm-tools";
import { deriveTextLayout, measureTextBody, type RenderOptions, renderSlidePng } from "@ptica/renderer/adapter";
import type { RenderSdk } from "@ptica/sdk/render";
import { prepareLayoutImages } from "./mcp-image.ts";

/** Resolve a stored document to the drawing form of the SDK, and inspect a slide with its text measured in the theme of the slide. */
export async function inspectView(sdk: RenderSdk<Deck>, stored: StoredDeck, slideId: string) {
  await document.fonts.ready;
  const deck = sdk.drawingDocument(stored);
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new Error(`Slide not found: ${slideId}`);
  const measured = { ...deck, theme: slideTheme(deck, slide) };
  return inspectSlide(deck, slideId, (body, width) => measureTextBody(measured, body, width, { document }));
}

/** Draw a slide of a stored document as a PNG with the rendering of the SDK. */
export async function renderView(
  sdk: RenderSdk<Deck>,
  stored: StoredDeck,
  slideId: string,
  width: number,
  options: Omit<RenderOptions, "document" | "width">,
): Promise<Uint8Array> {
  await document.fonts.ready;
  return renderSlidePng(sdk.drawingDocument(stored), slideId, sdk.renderOptions({ ...options, document, width }));
}

/** 配置の命令を計測して展開する。SVGは静的な画像だけを取り込み、そのバイト列を返す。 */
export async function layoutView(
  deck: StoredDeck,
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
