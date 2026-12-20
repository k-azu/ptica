import { type Diagnostic, OperationError } from "@ptica/core/app-api";
import { assertTemplateSet, migrateDeck, subsetSections, surfaceAssetIds, validateDeck } from "@ptica/core/engine";
import type { Deck, TemplateSet } from "@ptica/core/schema";
import { strFromU8 } from "fflate";
import { DocumentArchive } from "./archive.ts";
import { DEFAULT_MAX_DOCUMENT_BYTES, type SaveDocumentOptions, saveCheckedDocument } from "./save.ts";

export { DEFAULT_MAX_DOCUMENT_BYTES, type SaveDocumentOptions } from "./save.ts";

export interface DocumentData {
  deck: Deck;
  images: Record<string, Uint8Array>;
  /**
   * Warnings about what loading changed so that the document opens, such as an attachment to a missing image that it
   * removed. Absent when loading changed nothing.
   */
  diagnostics?: Diagnostic[];
}

/** 画像のバイト列の置き場。文書の一部としてアプリが持つ。アセットIDが組み込みのプロパティ名と衝突しないようプロトタイプを持たない。 */
export type ImageStore = Record<string, Uint8Array>;

export function createImageStore(images: Readonly<Record<string, Uint8Array>> = {}): ImageStore {
  return Object.assign(Object.create(null), images);
}

function checkedDeck(input: unknown): Deck {
  const errors = validateDeck(input).filter((d) => d.severity === "error");
  if (errors.length)
    throw new OperationError("invalid-document", `Invalid document or unsupported version: ${errors.map((e) => e.message).join(" / ")}`);
  return input as Deck;
}

/** JSONと画像を1つのZIPに保存する。ファイル操作・URLの解決は利用側が行う。 */
export function saveDocument(deck: Deck, images: Readonly<Record<string, Uint8Array>>, options: SaveDocumentOptions = {}): Uint8Array {
  return saveCheckedDocument(checkedDeck(deck), images, options);
}

/** サイズの上限は既定1GiB。破損・欠落・未対応の形式は文書を返さず失敗する。 */
export function loadDocument(data: Uint8Array, maxBytes = DEFAULT_MAX_DOCUMENT_BYTES): DocumentData {
  return readDocument(loadArchive(data, maxBytes));
}

function loadArchive(data: Uint8Array, maxBytes: number): Record<string, Uint8Array> {
  if (!Number.isSafeInteger(maxBytes) || maxBytes <= 0 || data.length > maxBytes)
    throw new OperationError("limit-exceeded", "The document file exceeds the size limit.");
  const archive = new DocumentArchive(data, maxBytes);
  const parts: Record<string, Uint8Array> = Object.create(null);
  for (const name of archive.names()) parts[name] = archive.read(name);
  return parts;
}

/** Read a JSON part. A part that is not JSON makes the document invalid, and the message says so instead of only the parser's. */
function readJson(bytes: Uint8Array, part: string): unknown {
  try {
    return JSON.parse(strFromU8(bytes));
  } catch (error) {
    throw new OperationError(
      "invalid-document",
      `Invalid document: ${part} is not valid JSON. ${error instanceof Error ? error.message : String(error)}`,
      { cause: error },
    );
  }
}

function readDocument(parts: Record<string, Uint8Array>): DocumentData {
  const manifest = parts["document.json"];
  if (!manifest) throw new OperationError("missing-part", "Missing document JSON.");
  const input = readJson(manifest, "document.json") as { format?: unknown; version?: unknown; deck?: unknown } | null;
  if (input?.format !== "ptica" || input.version !== 1) throw new OperationError("unsupported-format", "Unsupported document file format.");
  const diagnostics: Diagnostic[] = [];
  const deck = migrateDeck(input.deck, validateDeck, (warning) => diagnostics.push(warning)) as Deck;
  const images: Record<string, Uint8Array> = Object.create(null);
  for (const asset of deck.assets) {
    const bytes = parts[`assets/${asset.id}`];
    if (!bytes?.length) throw new OperationError("missing-media", `Missing image data: ${asset.id}`);
    images[asset.id] = bytes;
  }
  return diagnostics.length ? { deck, images, diagnostics } : { deck, images };
}

export interface TemplateSetData {
  template: TemplateSet;
  images: Record<string, Uint8Array>;
  /** Warnings about what loading changed so that the document opens, as in DocumentData. */
  diagnostics?: Diagnostic[];
}

/** Add template and layout names to a Ptica archive that can also be opened as a regular document. */
export function saveTemplateSet(
  template: TemplateSet,
  images: Readonly<Record<string, Uint8Array>>,
  options: SaveDocumentOptions = {},
): Uint8Array {
  assertTemplateSet(template);
  const { deck, ...metadata } = template;
  return saveCheckedDocument(checkedDeck(deck), images, options, metadata);
}

export function loadTemplateSet(data: Uint8Array, maxBytes = DEFAULT_MAX_DOCUMENT_BYTES): TemplateSetData {
  const parts = loadArchive(data, maxBytes);
  const metadata = parts["template-set.json"];
  if (!metadata) throw new OperationError("missing-part", "Missing template set information. Select a document containing a template set.");
  const { deck, images, diagnostics } = readDocument(parts);
  const raw = readJson(metadata, "template-set.json");
  if (!raw || typeof raw !== "object" || Array.isArray(raw) || "deck" in raw)
    throw new OperationError("invalid-template-set", "Invalid template set information.");
  const template = { ...raw, deck };
  assertTemplateSet(template);
  return { template: { ...template, deck }, images, ...(diagnostics && { diagnostics }) };
}

/** 再利用用のスライドと、そのスライドで使う画像だけを保存する。 */
export function saveSlideTemplate(deck: Deck, slideId: string, images: Readonly<Record<string, Uint8Array>>): Uint8Array {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "No slide to save.");
  const ids = new Set<string>();
  for (const surface of [slide, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])])
    for (const id of surfaceAssetIds(surface)) ids.add(id);
  return saveDocument(
    {
      ...deck,
      ...(deck.sections ? { sections: subsetSections(deck, [slide.id]) } : {}),
      slides: [slide],
      assets: deck.assets.filter((a) => ids.has(a.id)),
    },
    images,
  );
}
