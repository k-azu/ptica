import type { Static } from "typebox";
import type { Proposal as EngineProposal, ProposalInput } from "./editor.ts";
import { Editor as DocumentEditor, type EditorOptions } from "./editor.ts";
import * as factory from "./factory.ts";
import { jsonSchemaOf } from "./json-schema.ts";
import type { Operation as StoredOperation } from "./operations.ts";
import { Deck as BasicDeck, type SlideElement as BasicSlideElement, type Frame, SCHEMA_VERSION, type TextBody } from "./schema.ts";
import { createTable as table } from "./table.ts";
import { validateDeck as validateDocument, validateOperations as validateDocumentOperations } from "./validate.ts";

export { type Changes, locateElement, OperationError } from "./apply.ts";
export { align, distribute, moveBy, setPlainText } from "./commands.ts";
export { addConnector } from "./connectors.ts";
export type { EditorCreateOptions, EditorOptions, TransactionResult } from "./editor.ts";
export { groupElements, ungroupElements } from "./element-clipboard.ts";
export { customElements } from "./element-traits.ts";
export { type CustomElementDefinition, type ExtensionOptions, ExtensionRegistry, type GroupExtensionDefinition } from "./extensions.ts";
export { createFrame, createParagraph, createTextBody, createTextRun, createTextStyle, points } from "./factory.ts";
export type { Rect } from "./geometry.ts";
export { cropImageEdge, fitImage, panImageCrop, resizeImage } from "./image.ts";
export { addStandardMaster, createMasterLayout, upsertMasterLayout, upsertSlideMaster } from "./masters.ts";
export { duplicateElements, reorderElements, resizeShape, rotateElement } from "./object-commands.ts";
export { Operation } from "./operations.ts";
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
export { type DescribedIssue, describeSlideIssues, type SlideIssueOptions, scanSlideIssues } from "./slide-issues.ts";
export { sameJson } from "./snapshot.ts";
export { deleteTableAxis, insertTableAxis, resizeTableAxis, resizeTableAxisById, setTableCellProps } from "./table.ts";
export { setParagraphStyle, setTextStyle } from "./text-format.ts";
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
  return jsonSchemaOf(BasicDeck, { id: `urn:cupptx:schema:deck:v${SCHEMA_VERSION}` });
}
export function validateOperations(input: unknown) {
  return validateDocumentOperations(input);
}
export function validateDeck(input: unknown) {
  return validateDocument(input);
}
type StoredProposal = Omit<EngineProposal, "preview" | "operations"> & { preview: Document | null; operations: StoredOperation[] | null };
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
