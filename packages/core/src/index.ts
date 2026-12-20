export {
  type ApplyResult,
  applyOperation,
  type Changes,
  type ElementLocation,
  emptyChanges,
  getTextBody,
  locateElement,
  mergeChanges,
  OperationError,
} from "./apply.ts";
export { elementAssetIds, mapElementAssets, mapFillAssets, surfaceAssetIds } from "./asset-references.ts";
export { bulletNumbers } from "./bullets.ts";
export * from "./color.ts";
export * from "./commands.ts";
export {
  connectorBendAxis,
  connectorPathProps,
  insertConnectorDetour,
  insertConnectorSegmentDetour,
  moveConnectorBend,
  transposeConnectorPath,
} from "./connector-edit.ts";
export { connectorLocalPoints, connectorPathPoints } from "./connector-path.ts";
export {
  addConnector,
  type ConnectorOptions,
  connectionPoint,
  facingSides,
  type LinePoint,
  lineConnectionSites,
  lineEndpoints,
  moveLineEnd,
  resetConnectorRoute,
} from "./connectors.ts";
export * from "./custom-render-source.ts";
export * from "./deck.ts";
export {
  FormatText,
  MetadataTarget,
  type Operation,
  type OperationOf,
  type OperationType,
  SetMetadata,
  SetParagraphProps,
  type SettableElementProps,
} from "./drawing-operations.ts";
export * from "./drawing-view.ts";
export * from "./editor.ts";
export * from "./element-clipboard.ts";
export {
  boundGroups,
  customElements,
  documentIds,
  elementIds,
  elementTextBodies,
  isConnectionTarget,
  mapElementTextBodies,
  ownedIds,
  supportsFlowLayout,
  supportsTransform,
  type TextBodyLocation,
} from "./element-traits.ts";
export {
  type CreationSize,
  type CustomElementContent,
  type CustomElementCreation,
  type CustomElementDefinition,
  defineCommand,
  defineCustomElement,
  type ExtensionCommand,
  type ExtensionHook,
  type ExtensionOptions,
  ExtensionRegistry,
  findCustomElement,
  type GroupExtensionDefinition,
} from "./extensions.ts";
export * from "./factory.ts";
export * from "./find-replace.ts";
export * from "./flow-layout.ts";
export * from "./font-catalog.ts";
export { canonicalFontFamily, fontFamilyNames } from "./font-names.ts";
export * from "./format-copy.ts";
export {
  framePointToParent,
  frameVectorToParent,
  groupFrame,
  localBounds,
  normalizeAngle,
  type Point,
  parentPointToFrame,
  parentVectorToFrame,
  type Rect,
  visualBounds,
} from "./geometry.ts";
export * from "./group-resize.ts";
export * from "./header-footer.ts";
export * from "./image.ts";
export * from "./image-attachments.ts";
export * from "./json-schema.ts";
export * from "./master-import.ts";
export * from "./masters.ts";
export { migrateDeck } from "./migrate.ts";
export * from "./object-commands.ts";
export * from "./page-numbering.ts";
export * from "./preset-geometry.ts";
export * from "./quality.ts";
export * from "./rebase.ts";
export * from "./resize-snapping.ts";
export * from "./sections.ts";
export * from "./selection-format.ts";
export * from "./slide-issues.ts";
export * from "./slide-list.ts";
export * from "./snapping.ts";
export { copyJson, freezeSnapshot, memoizeOnSnapshot, sameJson } from "./snapshot.ts";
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
  tableCellFrame,
} from "./table.ts";
export * from "./table-clipboard.ts";
export * from "./template-set.ts";
export * from "./templates.ts";
export {
  applyStylePatch,
  canonicalJson,
  extractText,
  formatText,
  fragmentLength,
  mapTextPosition,
  normalizeDeck,
  paragraphLength,
  replaceText,
  resolvePosition,
  sameStyle,
  styleAt,
  TextRangeError,
  type TextStylePatch,
  textLength,
} from "./text.ts";
export * from "./text-fit.ts";
export * from "./text-format.ts";
export * from "./theme.ts";
// validate.ts also holds the editor's incremental drawing diagnostics, which are not part of the engine API.
export { type Diagnostic, schemaErrors, validateDeck, validateOperations, validateSlideChanges } from "./validate.ts";
