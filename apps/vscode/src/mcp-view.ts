// The inspection, drawing, layout and measuring that the extension host asks of the view for MCP.
// The webview of VS Code and the headless page of the evaluation use the same functions, so the evaluation measures and
// draws as the product does.
import type { Deck as StoredDeck } from "@ptica/core";
import type { ExtensionRegistry } from "@ptica/extension-office/app-api";
import { type Deck, inspectSlide, type Operation, slideTheme } from "@ptica/extension-office/model";
import type { TextMeasurement } from "@ptica/host-tools";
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

/** Measure and expand a layout command. Of the SVGs, it takes in only static images, and returns their bytes. */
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

/** The operations that fit the text of a write to its boxes, or the boxes to it. */
export async function measureView(write: TextMeasurement): Promise<Operation[]> {
  if (!write.preview) return [];
  await document.fonts.ready;
  return deriveTextLayout(write.preview, write.changes, { document });
}
