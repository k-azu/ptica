import type { Static } from "typebox";
import type {
  EditorCreateOptions as DocumentEditorCreateOptions,
  EditorOptions as DocumentEditorOptions,
  Proposal as EngineProposal,
  ProposalInput,
} from "./editor.ts";
import { Editor as DocumentEditor } from "./editor.ts";
import * as factory from "./factory.ts";
import { jsonSchemaOf } from "./json-schema.ts";
import type { Operation as StoredOperation } from "./operations.ts";
import { Deck as BasicDeck, type SlideElement as BasicSlideElement, type Frame, SCHEMA_VERSION, type TextBody } from "./schema.ts";
import { createTable as table } from "./table.ts";
import { validateDeck as validateDocument, validateOperations as validateDocumentOperations } from "./validate.ts";

// The application API of the core: creating, reading, checking and editing documents of the basic elements. Every name
// here is a compatibility promise, so add one only when an application needs it. The model entries of extensions (such
// as @ptica/extension-office/model) offer the same names for their documents, and a test keeps the lists equal.
// Extensions use @ptica/core/app-api, which adds the extension points and low-level helpers, and
// @ptica/core/operations, which holds the types of individual operations.
export { type Changes, OperationError } from "./apply.ts";
export * from "./commands.ts";
export { addConnector, type ConnectorOptions, type LinePoint, moveLineEnd, resetConnectorRoute } from "./connectors.ts";
export * from "./deck.ts";
export {
  Angle,
  AssetId,
  Autofit,
  Bullet,
  Color,
  ColorTransform,
  Connection,
  Connections,
  ConnectorPath,
  ConnectorRouting,
  Coordinate,
  CustomFallback,
  type CustomGeometry,
  DateField,
  FlowLayout,
  FontRef,
  HeaderFooter,
  Id,
  ImageAsset,
  ImageAttachment,
  ImageCrop,
  Inline,
  Length,
  Line,
  LineBreak,
  LineEnd,
  type MasterLayout,
  Metadata,
  OuterShadow,
  PATTERN_PRESETS,
  PageNumber,
  PageNumbering,
  Paragraph,
  type PatternPreset,
  Placeholder,
  Role,
  SCHEMA_VERSION,
  Section,
  type SlideMaster,
  Spacing,
  TABLE_BORDER_DASHES,
  TableBorder,
  type TableCell,
  TabStop,
  TEMPLATE_SET_VERSION,
  TEXT_VERTICAL_MODES,
  type TemplateSet,
  TextRun,
  TextStyle,
  TextVertical,
  Theme,
  ThemeColorName,
} from "./drawing-view.ts";
export type { ChangeEvent, Proposal, ProposalInput, TransactionCheck, TransactionInput, TransactionResult } from "./editor.ts";
export * from "./element-clipboard.ts";
export {
  createFrame,
  createParagraph,
  createTextBody,
  createTextRun,
  createTextStyle,
  DEFAULT_INSETS,
  DEFAULT_LINE_WIDTH,
  DEFAULT_SLIDE_SIZE,
  DEFAULT_THEME,
  degrees,
  EMU_PER_INCH,
  EMU_PER_POINT,
  inches,
  points,
} from "./factory.ts";
export * from "./find-replace.ts";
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
export { templateSetJsonSchema } from "./json-schema.ts";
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
// The names below narrow the document to the basic elements.
export { Operation } from "./operations.ts";
export { pageNumberElement, setPageNumbering, setSlideNumberVisibility } from "./page-numbering.ts";
export { PRESET_NAMES } from "./preset-geometry.ts";
export * from "./quality.ts";
export type { Conflict } from "./rebase.ts";
export {
  BASIC_GEOMETRIES,
  CustomElement,
  Deck,
  Fill,
  Frame,
  type GroupBinding,
  JsonValue,
  PresetGeometry,
  PropertyExtension,
  SlideElement,
  TextBody,
} from "./schema.ts";
export { addSection, deleteSection, moveSection, removeSection, renameSection } from "./sections.ts";
export { type DescribedIssue, describeSlideIssues, type SlideIssueOptions, scanSlideIssues } from "./slide-issues.ts";
export { duplicateSlides, moveSlides, resetSlideLayouts, toggleSlidesHidden } from "./slide-list.ts";
export {
  changeTableAxis,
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
export { extractText, formatText, replaceText, TextRangeError, type TextStylePatch } from "./text.ts";
export { autoFitTextBox, fitTextBox, type TextExtent, type TextMeasurer } from "./text-fit.ts";
export { changeListLevel, setParagraphStyle, setTextStyle, type TextTarget } from "./text-format.ts";
export { setTheme, slideTheme, type ThemePaletteEntry, themePalette } from "./theme.ts";
export type { Diagnostic } from "./validate.ts";

type Element = Static<typeof BasicSlideElement>;
type Shape = Extract<Element, { type: "shape" }>;
type Image = Extract<Element, { type: "image" }>;
type Group = Extract<Element, { type: "group" }>;

export type { Group as GroupElement, Image as ImageElement, Shape as ShapeElement };
export type TableElement = Extract<Element, { type: "table" }>;
export type Slide = Document["slides"][number];
type Document = Static<typeof BasicDeck>;
export function deckJsonSchema() {
  return jsonSchemaOf(BasicDeck, { id: `urn:ptica:schema:deck:v${SCHEMA_VERSION}` });
}
export function validateOperations(input: unknown) {
  return validateDocumentOperations(input);
}
export function validateDeck(input: unknown) {
  return validateDocument(input);
}
type StoredProposal = Omit<EngineProposal, "preview" | "operations"> & { preview: Document | null; operations: StoredOperation[] | null };
/** The options of an Editor. A host that uses extensions creates its editors with createSlideSdk from @ptica/sdk. */
export type EditorOptions = Omit<DocumentEditorOptions, "drawing" | "extensions">;
export type EditorCreateOptions = Omit<DocumentEditorCreateOptions, "drawing" | "extensions">;
export class Editor extends DocumentEditor {
  constructor(deck: Document, options: EditorOptions = {}) {
    super(deck, options);
  }
  override get deck(): Document {
    return super.deck as Document;
  }
  override command(name: string, input: unknown, deck = this.deck): StoredOperation[] {
    return super.command(name, input, deck) as StoredOperation[];
  }
  override propose(input: ProposalInput): StoredProposal {
    // 正本のスキーマを通った操作と文書だけがプレビューに入る。
    return super.propose(input) as StoredProposal;
  }
}
export function createEmptyDeck(): Document {
  return factory.createEmptyDeck() as Document;
}
export function createSlide(id: string, elements: Element[] = []): Document["slides"][number] {
  return factory.createSlide(id, elements) as Document["slides"][number];
}
export function createShape(id: string, geometry: Shape["geometry"], frame: Frame, overrides: Partial<Shape> = {}): Shape {
  return factory.createShape(id, geometry, frame, overrides) as Shape;
}
export function createTextBox(id: string, frame: Frame, text: TextBody, overrides: Partial<Shape> = {}): Shape {
  return factory.createTextBox(id, frame, text, overrides) as Shape;
}
export function createLine(
  id: string,
  from: { x: number; y: number },
  to: { x: number; y: number },
  options: { arrow?: boolean } & Partial<Shape> = {},
): Shape {
  return factory.createLine(id, from, to, options) as Shape;
}
export function createImage(id: string, assetId: string, frame: Frame, overrides: Partial<Image> = {}): Image {
  return factory.createImage(id, assetId, frame, overrides) as Image;
}
export function createGroup(
  id: string,
  children: Element[],
  overrides: Partial<Group> & Partial<Pick<Frame, "rot" | "flipH" | "flipV">> = {},
): Group {
  return factory.createGroup(id, children, overrides) as Group;
}
export function createTable(...args: Parameters<typeof table>): Extract<Element, { type: "table" }> {
  return table(...args) as Extract<Element, { type: "table" }>;
}
