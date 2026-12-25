export * from "./ai-change.ts";
export { applyOperation, type Changes, emptyChanges, getTextBody, locateElement, mergeChanges, OperationError } from "./apply.ts";
export { elementAssetIds, mapElementAssets, surfaceAssetIds } from "./asset-references.ts";
export { bulletNumbers } from "./bullets.ts";
export { changeUnits, joinUnits } from "./change-units.ts";
export * from "./color.ts";
export * from "./commands.ts";
export { connectorPathProps, insertConnectorDetour, insertConnectorSegmentDetour, transposeConnectorPath } from "./connector-edit.ts";
export { connectorLocalPoints, connectorPathPoints } from "./connector-path.ts";
export {
  addConnector,
  type ConnectorKind,
  connectionPoint,
  connectionSites,
  connectorKind,
  type LinePoint,
  lineConnectionSites,
  lineEndpoints,
  moveLineEnd,
  resetConnectorRoute,
  setConnectorKind,
} from "./connectors.ts";
export * from "./custom-render-source.ts";
export * from "./deck.ts";
export { FormatText, MetadataTarget, type Operation, type OperationOf, SetParagraphProps } from "./drawing-operations.ts";
export * from "./drawing-view.ts";
export * from "./editor.ts";
export * from "./element-clipboard.ts";
export { customElements, elementTextBodies, isConnectionTarget, supportsTransform } from "./element-traits.ts";
export { defineCommand, ExtensionRegistry } from "./extensions.ts";
export * from "./factory.ts";
export * from "./find-replace.ts";
export * from "./flow-layout.ts";
export * from "./font-catalog.ts";
export { fontFamilyNames } from "./font-names.ts";
export * from "./format-copy.ts";
export {
  childFrameToParent,
  childrenBounds,
  contentFrame,
  framePointToParent,
  frameVectorToParent,
  localBounds,
  normalizeAngle,
  parentPointToFrame,
  parentVectorToFrame,
  type Rect,
  visualBounds,
} from "./geometry.ts";
export * from "./header-footer.ts";
export * from "./image.ts";
export * from "./image-attachments.ts";
export * from "./json-schema.ts";
export * from "./layouts.ts";
export * from "./links.ts";
export * from "./master-import.ts";
export * from "./masters.ts";
export { migrateDeck } from "./migrate.ts";
export * from "./object-commands.ts";
export * from "./page-numbering.ts";
export * from "./preset-geometry.ts";
export * from "./quality.ts";
export * from "./rebase.ts";
export * from "./rebase-over.ts";
export { type ResizeDirection, resizeFrame, resizeHandlePoint } from "./resize-frame.ts";
export * from "./resize-snapping.ts";
export * from "./sections.ts";
export * from "./selection-format.ts";
export { resizeGroup, resizeSelection, rotateSelection, selectionFrame } from "./selection-transform.ts";
export * from "./sibling-commands.ts";
export * from "./slide-import.ts";
export * from "./slide-issues.ts";
export * from "./slide-list.ts";
export { slideSpace } from "./slide-space.ts";
export * from "./snapping.ts";
export { freezeSnapshot, memoizeOnSnapshot, sameJson } from "./snapshot.ts";
export { designSurfaces, findSurface, isSlide, type Surface, surfaceMaster, surfaceSource, surfaces } from "./surface.ts";
export {
  changeTableAxis,
  createTable,
  distributeTableAxis,
  fitTableRows,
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
  extractText,
  formatText,
  fragmentLength,
  mapTextPosition,
  paragraphLength,
  replaceText,
  resolvePosition,
  sameLink,
  styleAt,
  type TextLink,
  type TextStylePatch,
  textLength,
} from "./text.ts";
export * from "./text-fit.ts";
export * from "./text-format.ts";
export * from "./theme.ts";
// validate.ts also holds the editor's incremental drawing diagnostics, which are not part of the engine API.
export { type Diagnostic, validateDeck, validateOperations, validateSlideChanges } from "./validate.ts";
