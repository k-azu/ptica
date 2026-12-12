import { type ExportOptions, type ImportOptions, readPptx, writeParts, writePptx } from "@ptica/ooxml/adapter";
import type { Deck } from "./app-api.ts";
import { resolveOfficeDrawing } from "./drawing.ts";
import { officeExport, officeImport } from "./pptx-profile.ts";

export { nativeChartWriter } from "@ptica/extension-chart/pptx";
export * from "@ptica/ooxml";
export { chartGraphicFrame } from "@ptica/ooxml/chart";
export function exportPptx(deck: Deck, options: ExportOptions = {}) {
  return writePptx(resolveOfficeDrawing(deck), options, officeExport);
}
export function exportPptxParts(deck: Deck, options: ExportOptions = {}): ReturnType<typeof writeParts> {
  return writeParts(resolveOfficeDrawing(deck), options, officeExport);
}
export function importPptx(bytes: Uint8Array, options: ImportOptions = {}) {
  return readPptx(bytes, options, officeImport);
}
