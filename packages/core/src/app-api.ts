// The core's API for applications: the document, the edits that a user can make, and reading a document.
// @ptica/core and the model entries of extensions (such as @ptica/extension-office/model) re-export all of it.
// Helpers for interaction, layout, rendering and importing stay in @ptica/core/engine, which only the packages
// released with the core use. Add a name here when an application needs it to make an edit or read a document.

export {
  type ApplyResult,
  applyOperation,
  type Changes,
  type ElementLocation,
  getTextBody,
  locateElement,
  OperationError,
} from "./apply.ts";
export { elementAssetIds } from "./asset-references.ts";
export { resolveColor } from "./color.ts";
// Edits: each function returns the operations of one edit that a user can make.
export * from "./commands.ts";
export { connectorPathPoints } from "./connector-path.ts";
export {
  addConnector,
  type ConnectorOptions,
  connectionPoint,
  type LinePoint,
  lineEndpoints,
  moveLineEnd,
  resetConnectorRoute,
} from "./connectors.ts";
export { customFallbackImage } from "./custom-fallback.ts";
export * from "./deck.ts";
export * from "./drawing-operations.ts";
// The document, its operations and their checks.
export * from "./drawing-view.ts";
export * from "./editor.ts";
export * from "./element-clipboard.ts";
export { customElements, elementIds } from "./element-traits.ts";
export * from "./extensions.ts";
export * from "./factory.ts";
export * from "./find-replace.ts";
export {
  checkFonts,
  documentFonts,
  extendFontCatalog,
  type FontCatalog,
  type FontCatalogEntry,
  type FontCheckOptions,
  type FontDiagnostic,
  type FontEnvironment,
  type PowerPointTarget,
  standardFontCatalog,
} from "./font-catalog.ts";
export * from "./format-copy.ts";
export type { Rect } from "./geometry.ts";
export * from "./group-resize.ts";
export {
  type HeaderFooterInput,
  type HeaderFooterKind,
  headerFooterSettings,
  setHeaderFooter,
  setSlideHeaderFooter,
} from "./header-footer.ts";
export { cropImageEdge, fitImage, panImageCrop, resizeImage } from "./image.ts";
export { deckJsonSchema, jsonSchemaOf, templateSetJsonSchema } from "./json-schema.ts";
export * from "./master-import.ts";
export {
  addStandardMaster,
  applyMasterLayout,
  createMasterLayout,
  deleteMasterLayout,
  deleteSlideMaster,
  detachMasterLayout,
  masterPlaceholder,
  resetMasterLayout,
  setDefaultMasterLayout,
  slideMasterLayout,
  upsertMasterLayout,
  upsertSlideMaster,
} from "./masters.ts";
export * from "./migrate.ts";
export * from "./object-commands.ts";
export { pageNumberElement, setPageNumbering, setSlideNumberVisibility } from "./page-numbering.ts";
export { PRESET_NAMES } from "./preset-geometry.ts";
// Reading a document.
export * from "./quality.ts";
export * from "./rebase.ts";
export { addSection, deleteSection, moveSection, removeSection, renameSection } from "./sections.ts";
export { type DescribedIssue, describeSlideIssues, type SlideIssueOptions, scanSlideIssues } from "./slide-issues.ts";
export { duplicateSlides, moveSlides, resetSlideLayouts, toggleSlidesHidden } from "./slide-list.ts";
export { sameJson } from "./snapshot.ts";
export {
  changeTableAxis,
  createTable,
  deleteTableAxis,
  distributeTableAxis,
  fitTableRows,
  insertTableAxis,
  mergeTableCells,
  resizeTable,
  resizeTableAxis,
  resizeTableAxisById,
  setTableCellProps,
  splitTableCell,
  type TableRange,
  tableCellAt,
} from "./table.ts";
export { clearTableCells, pasteTableTsv, tableToTsv } from "./table-clipboard.ts";
export { createTemplateSet, insertTemplateLayout, validateTemplateSet } from "./template-set.ts";
export * from "./templates.ts";
export { extractText, formatText, normalizeDeck, replaceText, TextRangeError, type TextStylePatch, textLength } from "./text.ts";
export { autoFitTextBox, fitTextBox, type TextExtent, type TextMeasurer } from "./text-fit.ts";
export { changeListLevel, setParagraphStyle, setTextStyle, type TextTarget } from "./text-format.ts";
export { setTheme, slideTheme, type ThemePaletteEntry, themePalette } from "./theme.ts";
export { type Diagnostic, schemaErrors, validateDeck, validateOperations } from "./validate.ts";
