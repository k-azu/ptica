import { PptxImportError } from "./diagnostics.ts";

/**
 * Text that import writes into the document: the frames that stand in for content it cannot convert, and names that the
 * source does not give. The defaults are Japanese, like the rest of the default document content.
 */
export interface ImportLabels {
  /** A table that cannot be converted. */
  unsupportedTable: string;
  /** A group whose child extents are zero. */
  unsupportedGroup: string;
  /** An image whose data cannot be read. */
  unreadableImage: string;
  /** SmartArt without a saved drawing that can be shown. */
  unsupportedSmartArt: string;
  /** A shape with unsupported geometry and nothing else to show. */
  unsupportedShape: string;
  /** Any other element that cannot be converted. */
  unsupportedElement: string;
  /** The name of a chart series without one, from its index counted from 0. */
  seriesName(index: number): string;
  /** The name of a theme without one. */
  themeName: string;
  /** The name of a slide master without one. */
  masterName: string;
  /** The name of a layout without one. */
  layoutName: string;
  /** The name of the text box made from the text of a SmartArt shape. */
  smartArtText: string;
}

export const DEFAULT_IMPORT_LABELS: Readonly<ImportLabels> = Object.freeze({
  unsupportedTable: "未対応の表",
  unsupportedGroup: "未対応のグループ",
  unreadableImage: "画像を読み込めません",
  unsupportedSmartArt: "未対応のSmartArt",
  unsupportedShape: "未対応の図形",
  unsupportedElement: "未対応の要素",
  seriesName: (index: number) => `系列${index + 1}`,
  themeName: "インポート",
  masterName: "マスター",
  layoutName: "レイアウト",
  smartArtText: "SmartArtの本文",
});

/** Names in the document are at most 120 characters, the limit of master and layout names. */
const MAX_LABEL_LENGTH = 120;

function checkedLabel(key: string, value: unknown): string {
  if (typeof value !== "string" || !value.trim() || value.length > MAX_LABEL_LENGTH)
    throw new PptxImportError("invalid-options", `The import label ${key} must be text of 1 to ${MAX_LABEL_LENGTH} characters.`);
  return value;
}

/** The labels with the host's overrides, checked so that the document they go into stays valid. */
export function importLabels(overrides: Partial<ImportLabels> = {}): Readonly<ImportLabels> {
  const labels = { ...DEFAULT_IMPORT_LABELS, ...overrides };
  const { seriesName } = labels;
  if (typeof seriesName !== "function") throw new PptxImportError("invalid-options", "The import label seriesName must be a function.");
  for (const [key, value] of Object.entries(labels)) if (key !== "seriesName") checkedLabel(key, value);
  return Object.freeze({ ...labels, seriesName: (index: number) => checkedLabel("seriesName", seriesName(index)) });
}
