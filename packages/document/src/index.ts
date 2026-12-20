import { type Diagnostic, OperationError } from "@ptica/core/app-api";
import { assertTemplateSet, migrateDeck, subsetSections, surfaceAssetIds, validateDeck } from "@ptica/core/engine";
import type { Deck, TemplateSet } from "@ptica/core/schema";
import { writeZip, type ZipEntries } from "@ptica/zip";
import { strFromU8, strToU8 } from "fflate";
import { DocumentArchive, MAX_ARCHIVE_FILES, partName } from "./archive.ts";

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

/** 保存と読み込みに共通の既定のサイズ上限（圧縮・展開とも）。同じ既定で保存した文書は必ず読み込める。 */
export const DEFAULT_MAX_DOCUMENT_BYTES = 1024 * 1024 * 1024;

export interface SaveDocumentOptions {
  /** 保存できるサイズの上限。読み込みの maxBytes と同じ値を指定する。 */
  maxBytes?: number;
}

function checkedDeck(input: unknown): Deck {
  const errors = validateDeck(input).filter((d) => d.severity === "error");
  if (errors.length)
    throw new OperationError("invalid-document", `Invalid document or unsupported version: ${errors.map((e) => e.message).join(" / ")}`);
  return input as Deck;
}

/** JSONと画像を1つのZIPに保存する。ファイル操作・URLの解決は利用側が行う。 */
export function saveDocument(deck: Deck, images: Readonly<Record<string, Uint8Array>>, options: SaveDocumentOptions = {}): Uint8Array {
  return saveArchive(deck, images, options);
}

const mib = (bytes: number) => Math.ceil(bytes / (1024 * 1024));
/** The archive entry of an image. Saving fails here for an ID that reading would reject as an entry name. */
function checkedAssetPath(id: string): string {
  const path = `assets/${id}`;
  try {
    return partName(path);
  } catch {
    throw new OperationError("invalid-id", `Cannot save this document. The image ID "${id}" cannot be used as a file name for reopening.`);
  }
}

/** 読み込めないファイルを書かないように、上限を超える文書は保存の前に失敗させる。 */
function checkDocumentSize(bytes: number, maxBytes: number): void {
  if (bytes > maxBytes)
    throw new OperationError(
      "limit-exceeded",
      `Cannot save this document (about ${mib(bytes)} MiB). It exceeds the ${mib(maxBytes)} MiB limit for reopening. Remove or resize images.`,
    );
}

function saveArchive(
  deck: Deck,
  images: Readonly<Record<string, Uint8Array>>,
  options: SaveDocumentOptions,
  template?: Omit<TemplateSet, "deck">,
): Uint8Array {
  const maxBytes = options.maxBytes ?? DEFAULT_MAX_DOCUMENT_BYTES;
  checkedDeck(deck);
  const files: ZipEntries = {};
  // 画像（PNG・JPEG・GIF）は圧縮済みなので、もう一度圧縮せずに格納する。
  const put = (path: string, data: Uint8Array, level: 0 | 6) => {
    files[path] = [data, { level }];
  };
  put("document.json", strToU8(JSON.stringify({ format: "ptica", version: 1, deck })), 6);
  if (template) put("template-set.json", strToU8(JSON.stringify(template)), 6);
  for (const asset of deck.assets) {
    const bytes = Object.hasOwn(images, asset.id) ? images[asset.id] : undefined;
    if (!bytes?.length) throw new OperationError("missing-media", `Missing image data: ${asset.id}`);
    put(checkedAssetPath(asset.id), bytes, 0);
  }
  const count = Object.keys(files).length;
  if (count > MAX_ARCHIVE_FILES)
    throw new OperationError(
      "limit-exceeded",
      `Cannot save this document (${count} files). It exceeds the limit of ${MAX_ARCHIVE_FILES} files for reopening. Remove images.`,
    );
  checkDocumentSize(
    Object.values(files).reduce((sum, file) => sum + (file as [Uint8Array, unknown])[0].length, 0),
    maxBytes,
  );
  const archive = writeZip(files);
  // 画像は無圧縮で格納するので、ZIPの見出しの分だけ展開後より大きくなることがある。
  checkDocumentSize(archive.length, maxBytes);
  return archive;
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
  return saveArchive(deck, images, options, metadata);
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
