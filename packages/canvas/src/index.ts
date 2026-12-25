export type {
  CanvasCellRange,
  CanvasChange,
  CanvasDrawingContext,
  CanvasFit,
  CanvasGesture,
  CanvasImagesApi,
  CanvasMessage,
  CanvasMode,
  CanvasOutputApi,
  CanvasSelectionRects,
  CanvasState,
  CanvasTableApi,
  CanvasTextApi,
  CanvasViewApi,
  CanvasViewportInsets,
  ShapeAdjustments,
  ShapeHandle,
  ShapePoint,
  ShapePoints,
  ShapeSegment,
  SlideCanvasOptions,
  ViewGuides,
} from "./canvas-api.ts";
export type { CanvasClipboardApi, PastedSlides } from "./canvas-clipboard.ts";
export type { CanvasFindApi } from "./canvas-find.ts";
export type { CanvasMenuApi } from "./canvas-menu.ts";
export type { PrintOptions } from "./canvas-output.ts";
export { CanvasZoom } from "./canvas-zoom.ts";
export type { ClipboardContent } from "./clipboard.ts";
export { COMMAND_NAMES, CONNECTOR_NAMES } from "./command-names.ts";
export { ContextMenu, type MenuItem, type MenuPlace } from "./context-menu.ts";
export type { CanvasDocumentCodec, CanvasDocumentData } from "./document-codec.ts";
export { createDocumentEditor, type DocumentEditorOptions } from "./document-editor.ts";
// What a person reads of a failure, for the parts of an editor around the canvas.
export { editFailed, type FailureAdvice, failureAdvice, failureText, transactionError } from "./failure.ts";
export { type FontChoice, type FontChoiceOptions, getFontChoices, queryLocalFontFamilies } from "./fonts.ts";
export { imageMatchesAsset, readImageFile, readInsertableImage } from "./image-file.ts";
export type { Insertion } from "./insertion.ts";
export {
  type CanvasKeyName,
  canvasKeys,
  findKeys,
  type KeyPress,
  KeyTable,
  keyLabel,
  passesOn,
  placingKeys,
  shapingKeys,
  textKeys,
} from "./key-table.ts";
export { whenPersonIdle } from "./person-idle.ts";
export type { CanvasPlugin, CanvasPluginContext, CanvasPluginInstance, CanvasPluginUpdate } from "./plugins.ts";
export { SlideCanvas } from "./slide-canvas.ts";
export { drawnLink, isOpenableUrl, openUrl } from "./text-link.ts";
export { TEXT_SIZES } from "./text-sizes.ts";
