import type { Deck } from "@ptica/core/app-api";
import type { Deck as BasicDeck } from "@ptica/core/basic";
import { basicDrawing } from "./basic-drawing.ts";

const basicExport = { validateDrawing: (deck: Deck) => basicDrawing(deck).diagnostics };

import { type ExportOptions, writeParts, writePptx } from "./export.ts";
import { type ImportOptions, readPptx } from "./import/convert.ts";

export { DeckValidationError, type ExportOptions, type ExportResult } from "./export.ts";
export { type DocumentExporter, ExporterRegistry } from "./exporters.ts";
export type {
  PptxGraphicData,
  PptxGraphicFrameContext,
  PptxGraphicFrameWriter,
  PptxGraphicPart,
  PptxGroupFrameWriter,
} from "./graphic-frames.ts";
export type { ImportOptions, ImportResult } from "./import/convert.ts";
export { type ImportDiagnostic, type ImportSource, PptxImportError } from "./import/diagnostics.ts";
export type { PptxElementReadContext, PptxElementReader } from "./import/element-readers.ts";
export type {
  PptxDiagramBindingContext,
  PptxDiagramBindingReader,
  PptxGraphicFrameReadContext,
  PptxGraphicFrameReader,
  PptxPartRelations,
  PptxReadPart,
} from "./import/graphic-frames.ts";
export type { ImportLabels } from "./import/labels.ts";
export { DEFAULT_IMPORT_LIMITS, type ImportLimits } from "./import/limits.ts";
export type { XmlNode as PptxXmlNode } from "./import/xml.ts";
export type { PptxElementWriteContext, PptxElementWriter } from "./slide.ts";
export type { DocumentProperties } from "./templates.ts";
export function exportPptx(deck: Deck, options: ExportOptions = {}) {
  return writePptx(deck, options, basicExport);
}
export function exportPptxParts(deck: Deck, options: ExportOptions = {}) {
  return writeParts(deck, options, basicExport);
}
export function importPptx(bytes: Uint8Array, options: ImportOptions = {}) {
  const result = readPptx(bytes, options, { projectDrawing: basicDrawing });
  return { ...result, deck: result.deck as BasicDeck };
}
