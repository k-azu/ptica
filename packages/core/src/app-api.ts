// The core's API for extensions: everything an application uses, plus what an extension needs to define elements, commands
// and hooks and to read documents directly. @ptica/core and the model entries of extensions (such as
// @ptica/extension-office/model) re-export the part that applications use, with the names listed in basic.ts.
// The types of individual operations are in @ptica/core/operations. Helpers for interaction, layout, rendering,
// importing and rebasing proposals stay in @ptica/core/engine, which only the packages released with the core use.

export {
  type AiChange,
  type AiChangeStep,
  type ChangePart,
  type ChangeState,
  changeState,
  revertOperations,
  type Standing,
  standingWithout,
  writtenMembers,
} from "./ai-change.ts";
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
export * from "./custom-geometry.ts";
export * from "./deck.ts";
export type { Operation } from "./drawing-operations.ts";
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
export { migrateDeck } from "./migrate.ts";
export * from "./object-commands.ts";
export { pageNumberElement, setPageNumbering, setSlideNumberVisibility } from "./page-numbering.ts";
export { PRESET_NAMES, shapeTextRect } from "./preset-geometry.ts";
export { type ProposalUnit, proposalUnits, type UnitMember } from "./proposal-units.ts";
export * from "./quality.ts";
export type { Conflict } from "./rebase.ts";
export { addSection, deleteSection, moveSection, removeSection, renameSection } from "./sections.ts";
export type { PaintEdit, TableBorderTarget, TextFormat } from "./selection-format.ts";
export * from "./shape-adjustments.ts";
export { type DescribedIssue, describeSlideIssues, type SlideIssueOptions, scanSlideIssues } from "./slide-issues.ts";
export { duplicateSlides, moveSlides, resetSlideLayouts, toggleSlidesHidden } from "./slide-list.ts";
export type { SnapGuide } from "./snapping.ts";
export { isSnapshot, sameJson } from "./snapshot.ts";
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
export { changeListLevel, setParagraphStyle, setTextStyle, type TextLocation, type TextTarget } from "./text-format.ts";
export { setTheme, slideTheme, type ThemePaletteEntry, themedDeck, themePalette } from "./theme.ts";
export { type Diagnostic, schemaErrors, validateDeck, validateOperations } from "./validate.ts";
