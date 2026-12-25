import { type Deck, type Diagnostic, OperationError, validateDeck } from "@ptica/core";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { findSurface } from "@ptica/core/engine";
import type { ExportOptions } from "@ptica/ooxml";
import { CustomRendererRegistry, type RenderOptions, renderSlide, type SlideView } from "@ptica/renderer";
import { type DrawStaticImages, prepareCustomAssetSelection } from "@ptica/renderer/adapter";
import { distinctDiagnostics } from "./diagnostics.ts";
import { createSlideSdk, type SlideExtension, type SlideSdk } from "./index.ts";

/** An extension for createRenderSdk: the extension of createSlideSdk with what rendering adds. */
export interface RenderExtension<View extends DrawingDeck = DrawingDeck> extends SlideExtension<View> {
  /** The renderers of the custom elements that the extension adds. */
  renderers?: CustomRendererRegistry;
  diagramTextIds?: RenderOptions["diagramTextIds"];
}

/** The result of createRenderSdk: the SDK of createSlideSdk, with the rendering of the registered extensions. */
export interface RenderSdk<View extends DrawingDeck = DrawingDeck> extends SlideSdk<View> {
  readonly customRenderers: CustomRendererRegistry;
  /** Give a host that shows documents in the drawing form, such as a canvas, the checks and rendering of the SDK. */
  renderOptions(options?: RenderOptions): RenderOptions;
  /**
   * Draw a slide of a document in the stored form, or the layout or the master with this ID, and return its view. Call dispose when the slide leaves the page. The
   * view draws the drawing form: to draw the slide again, pass update the result of drawingDocument.
   */
  renderSlide(deck: Deck, slideId: string, options?: RenderOptions): SlideView;
  /** As SlideSdk.exportPptx. Without drawStaticImages, it draws the static images on this page with the registered renderers. */
  exportPptx(
    deck: Deck,
    images?: Readonly<Record<string, Uint8Array>>,
    options?: ExportOptions & { drawStaticImages?: DrawStaticImages },
  ): Promise<{ data: Uint8Array; diagnostics: Diagnostic[] }>;
}

/**
 * Assemble the SDK of a host that renders slides. It throws when a custom element of the extensions has no renderer of
 * the same version, which happens when a host passes the bundle of an extension's main entry instead of its ./renderer.
 */
export function createRenderSdk<View extends DrawingDeck = Deck>(...extensions: RenderExtension<View>[]): RenderSdk<View> {
  const sdk = createSlideSdk(...extensions);
  const renderers = CustomRendererRegistry.combine(...extensions.flatMap((e) => (e.renderers ? [e.renderers] : [])));
  for (const { id, version } of sdk.extensions.capabilities()) {
    if (sdk.extensions.definition(id) && renderers.get(id)?.version !== version)
      throw new OperationError(
        "missing-renderer",
        `No renderer for the custom element ${id}@${version}. Register the bundle from the ./renderer entry of its extension.`,
      );
  }
  const { drawing } = sdk.editorOptions();
  const validateDocument = (view: DrawingDeck) =>
    drawing
      ? distinctDiagnostics([...validateDeck(drawing.store(view) as Deck), ...(drawing.validate?.(view) ?? [])])
      : validateDeck(view as Deck);
  const textIds = extensions.flatMap((e) => (e.diagramTextIds ? [e.diagramTextIds] : []));
  function renderOptions(options: RenderOptions = {}): RenderOptions {
    return {
      ...options,
      validateDocument,
      customRenderers: renderers,
      diagramTextIds: (group) => {
        for (const reader of textIds) {
          const ids = reader(group);
          if (ids) return ids;
        }
        return undefined;
      },
    };
  }
  const drawHere: DrawStaticImages = (view, images, ids) => prepareCustomAssetSelection(view, { ...images }, renderOptions(), ids);
  return {
    ...sdk,
    customRenderers: renderers,
    renderOptions,
    renderSlide(deck, slideId, options = {}) {
      const view = sdk.drawingDocument(deck),
        slide = findSurface(view, slideId);
      if (!slide) throw new OperationError("not-found", `Slide not found: ${slideId}`);
      return renderSlide(view, slide, renderOptions(options));
    },
    exportPptx: (deck, images, options = {}) =>
      sdk.exportPptx(deck, images, { ...options, drawStaticImages: options.drawStaticImages ?? drawHere }),
  };
}
