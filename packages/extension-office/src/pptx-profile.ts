import { chartExtension } from "@ptica/extension-chart";
import { smartArtExtension } from "@ptica/extension-smartart";
import type { PptxExportProfile, PptxImportProfile } from "@ptica/ooxml/adapter";
import { ExtensionRegistry, validateDeck } from "./app-api.ts";

export const officeImport: PptxImportProfile = {
  validateDocument: validateDeck,
  ...chartExtension.import,
  ...smartArtExtension.import,
};

export const officeExport: PptxExportProfile = {
  validateDocument: validateDeck,
  extensions: ExtensionRegistry.combine(chartExtension.model, smartArtExtension.model),
  ...chartExtension.export,
  ...smartArtExtension.export,
};
