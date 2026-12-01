import { chartPlugin } from "@ptica/extension-chart/pptx";
import { smartArtPlugin } from "@ptica/extension-smartart/pptx";
import type { PptxExportProfile, PptxImportProfile } from "@ptica/ooxml/adapter";
import { ExtensionRegistry, validateDeck } from "./model.ts";

export const officeImport: PptxImportProfile = {
  validateDocument: validateDeck,
  ...chartPlugin.import,
  ...smartArtPlugin.import,
};

export const officeExport: PptxExportProfile = {
  validateDocument: validateDeck,
  extensions: ExtensionRegistry.combine(chartPlugin.model, smartArtPlugin.model),
  ...chartPlugin.export,
  ...smartArtPlugin.export,
};
