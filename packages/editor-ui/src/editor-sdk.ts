import type { CanvasPlugin, SlideCanvasOptions } from "@ptica/canvas";
import type { Deck } from "@ptica/core";
import { moveShapeAdjustment, OperationError, shapeAdjustmentHandles, shapePoints } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";
import { createRenderSdk, type RenderExtension, type RenderSdk } from "@ptica/sdk/render";
import type { EditorUiExtension } from "./extensions.ts";

/**
 * An extension for createEditorSdk: the extension of createRenderSdk with what the standard editor adds. Extension
 * packages export it from their ./ui entry, such as officeEditorExtension of @ptica/extension-office/ui.
 */
export interface EditorExtension<View extends DrawingDeck = DrawingDeck> extends RenderExtension<View> {
  /** The parts of the standard UI that edit the extension's content. */
  ui?: readonly EditorUiExtension[];
  /** What the extension gives the canvas. */
  canvas?: { plugins?: readonly CanvasPlugin[] };
}

/** The result of createEditorSdk: the SDK of createRenderSdk, with the parts of the standard UI and the canvas options. */
export interface EditorSdk<View extends DrawingDeck = DrawingDeck> extends RenderSdk<View> {
  /** The parts of the standard UI in the order of their extensions. StandardEditor shows them. */
  readonly ui: readonly EditorUiExtension[];
  /**
   * The options of a SlideCanvas that shows the documents of this SDK: its rendering, the .ptica codec of its clipboard,
   * the adjustment handles of shapes and the plugins of the extensions. A host that shows the canvas alone spreads them.
   */
  canvasOptions(): Required<Pick<SlideCanvasOptions, "configureRendering" | "customRenderers" | "documentCodec" | "adjustments">> &
    Pick<SlideCanvasOptions, "plugins">;
}

/**
 * Assemble the SDK of the standard editor. Besides the checks of createRenderSdk, it throws when two UI parts have the
 * same ID, or when a UI part edits a custom element that no extension registers at the same version, which happens when
 * a host passes a UI part without the extension of its element.
 */
export function createEditorSdk<View extends DrawingDeck = Deck>(...extensions: EditorExtension<View>[]): EditorSdk<View> {
  const sdk = createRenderSdk(...extensions);
  const ui = extensions.flatMap((extension) => extension.ui ?? []);
  const ids = new Set<string>();
  for (const part of ui) {
    if (ids.has(part.id)) throw new OperationError("duplicate-id", `Duplicate UI extension ID: ${part.id}`);
    ids.add(part.id);
    const custom = part.customElement;
    if (custom && sdk.extensions.definition(part.id)?.version !== custom.version)
      throw new OperationError(
        "unknown-extension",
        `The SDK does not register version ${custom.version} of the custom element ${part.id}. Add its extension to createEditorSdk.`,
      );
  }
  const plugins = extensions.flatMap((extension) => extension.canvas?.plugins ?? []);
  // The canvas copies documents in either form with the drawing type of the core, which every View extends.
  const documents: RenderSdk = sdk;
  return {
    ...sdk,
    ui,
    canvasOptions: () => ({
      configureRendering: (options) => sdk.renderOptions(options),
      customRenderers: sdk.customRenderers,
      // Copying and pasting slides and elements write and read .ptica data with the checks of this SDK.
      documentCodec: {
        saveDocument: (deck, images, options) => documents.saveDocument(deck, images, options),
        loadDocument: (bytes, maxBytes) => documents.loadDocument(bytes, maxBytes === undefined ? {} : { maxBytes }),
      },
      // The adjustment handles work on the core drawing values, so they need no extension.
      adjustments: { handles: shapeAdjustmentHandles, move: moveShapeAdjustment, points: shapePoints },
      ...(plugins.length ? { plugins } : {}),
    }),
  };
}
