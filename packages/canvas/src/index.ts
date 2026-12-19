export type {
  CanvasCellRange,
  CanvasGesture,
  CanvasImagesApi,
  CanvasMode,
  CanvasOutputApi,
  CanvasTableApi,
  CanvasTextApi,
  CanvasViewApi,
  ShapeAdjustments,
  ShapeHandle,
} from "./canvas-api.ts";
export type { CanvasClipboardApi } from "./canvas-clipboard.ts";
export type { CanvasFindApi } from "./canvas-find.ts";
export type { PrintOptions } from "./canvas-output.ts";
export { CanvasZoom } from "./canvas-zoom.ts";
export type { ClipboardContent } from "./clipboard.ts";
export { ContextMenu, type MenuItem } from "./context-menu.ts";
export type { CanvasDocumentCodec, CanvasDocumentData } from "./document-codec.ts";
export { createDocumentEditor, type DocumentEditorOptions } from "./document-editor.ts";
export { type FontChoice, type FontChoiceOptions, getFontChoices, queryLocalFontFamilies } from "./fonts.ts";
export { imageMatchesAsset, readImageFile, readInsertableImage } from "./image-file.ts";
export type { CanvasPlugin, CanvasPluginContext, CanvasPluginInstance, CanvasPluginUpdate } from "./plugins.ts";
export {
  type CanvasChange,
  type CanvasDrawingContext,
  type CanvasProposal,
  type CanvasState,
  type CanvasViewportInsets,
  SlideCanvas,
  type SlideCanvasOptions,
  type ViewGuides,
} from "./slide-canvas.ts";
