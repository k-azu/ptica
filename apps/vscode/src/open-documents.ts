// The documents open in the slide editor: each with its session, its images and the views that follow it. It uses no API
// of VS Code besides the messages to a panel, so tests run it with a view of their own.
import type { Deck } from "@ptica/extension-office/model";
import { DocumentSession, toolError } from "@ptica/host-tools";
import type * as vscode from "vscode";
import type { DocumentAutoSave } from "./auto-save.ts";
import { documentSdk } from "./extensions.ts";
import type { ImageTransfer } from "./image-transfer.ts";
import type { HostResult, Snapshot, ToView } from "./protocol.ts";
import type { DocumentData, SlideDocument } from "./slide-document.ts";

/** A slide document open in the slide editor, with its session and views. */
export interface OpenDocument {
  autoSave?: DocumentAutoSave;
  document: SlideDocument;
  session: DocumentSession;
  /**
   * The bytes of every image that a version of the document had while it is open. Taking a change back can bring in an
   * image that the current version does not use.
   */
  images: Record<string, Uint8Array>;
  /** Images read for a call or sent with an edit, until the call or the edit ends. A write takes those that it uses. */
  stagedImages: Record<string, Uint8Array>;
  panels: Set<vscode.WebviewPanel>;
  ready: Map<vscode.WebviewPanel, { promise: Promise<void>; resolve(): void }>;
  transfers: WeakMap<vscode.WebviewPanel, ImageTransfer>;
  requests: Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>;
}
/** The documents open in the slide editor, by URI. */
export const documents = new Map<string, OpenDocument>();

/** The bytes of the images of a version, from the document or staged for the write that makes the version. */
export function imagesFor(model: Pick<OpenDocument, "images" | "stagedImages">, deck: Pick<Deck, "assets">): Record<string, Uint8Array> {
  return Object.fromEntries(
    deck.assets.map((asset) => {
      const bytes = model.images[asset.id] ?? model.stagedImages[asset.id];
      if (!bytes) throw toolError("image-unavailable", `Image data not found: ${asset.id}`, { assetId: asset.id });
      return [asset.id, bytes];
    }),
  );
}

/** Adds the images of a version to those that the document had. They go into a new object, since versions keep theirs. */
function keepImages(model: OpenDocument, images: Readonly<Record<string, Uint8Array>>): void {
  model.images = Object.assign(Object.create(null), model.images, images);
}

/** The origin of an edit that a view sent. The view has it already, so the document does not send it back. */
export const FROM_VIEW = "view";

// The IDs of changes follow one sequence across every open document, so an agent that mixes up documents never names a
// change of another document.
let changeSequence = 0;

/**
 * Opens a document in a session. Every write, of the person or of an agent, is one edit of VS Code's undo stack and
 * takes its images along, and the views hear of every change that they did not make.
 */
export function createModel(document: SlideDocument): OpenDocument {
  let model: OpenDocument;
  const session = new DocumentSession(
    documentSdk(),
    document.data.deck,
    async (deck, { mergeKey }, isCurrent) => {
      if (!isCurrent()) return false;
      const images = imagesFor(model, deck);
      document.edit(deck, images, mergeKey);
      keepImages(model, images);
      return true;
    },
    { changeId: () => `c${++changeSequence}`, reload: () => showVersion(model, document.data) },
  );
  model = {
    document,
    session,
    images: document.data.images,
    stagedImages: Object.create(null),
    panels: new Set(),
    ready: new Map(),
    transfers: new WeakMap(),
    requests: new Map(),
  };
  session.editor.subscribe(({ version, operations, origin }) => {
    if (origin === FROM_VIEW) return;
    for (const panel of model.panels) {
      const images = model.transfers.get(panel)!.take(model.images);
      void post(panel, { kind: "patch", patch: { baseVersion: version - 1, version, operations, images } });
    }
  });
  session.changes.subscribe(({ arrived }) => {
    for (const panel of model.panels) void post(panel, { kind: "changes", ...(arrived ? { arrived } : {}) });
  });
  return model;
}

/** A change beside the document, for a view to draw with the images that taking a part back would bring in. */
export function compareChange(model: OpenDocument, id: string, panel: vscode.WebviewPanel): HostResult<"compareChange"> {
  const comparison = model.session.changes.compare(id);
  if (!comparison) return null;
  const assets = comparison.parts.flatMap(({ operations }) => operations.flatMap((op) => (op.type === "insertAsset" ? [op.asset] : [])));
  return { comparison, images: model.transfers.get(panel)!.take(imagesFor(model, { assets })) };
}

/** Show a version that undo, redo or a read of the file restored. A version that the session rejects is not shown. */
export function showVersion(model: OpenDocument, data: DocumentData): void {
  keepImages(model, data.images);
  if (model.session.ingest(data.deck).length) return;
  // The Editor told the views of nothing, and a snapshot also holds what is not in the document.
  for (const panel of model.panels) void post(panel, { kind: "state", state: snapshot(model, panel) });
}

function fileState(model: OpenDocument): { title: string; dirty: boolean } {
  return {
    title: model.document.uri.path
      .split("/")
      .pop()!
      .replace(/\.ptica$/i, ""),
    dirty: model.document.isDirty,
  };
}
export function postFileState(model: OpenDocument): void {
  for (const panel of model.panels) void post(panel, { kind: "file_state", ...fileState(model) });
}
export function snapshot(model: OpenDocument, panel: vscode.WebviewPanel, resetImages = false): Snapshot {
  return {
    extensions: model.session.editor.extensions.capabilities(),
    ...fileState(model),
    deck: model.session.editor.deck,
    version: model.session.editor.version,
    images: model.transfers.get(panel)!.take(model.images, resetImages),
  };
}
export function post(panel: vscode.WebviewPanel, message: ToView): Thenable<boolean> {
  return panel.webview.postMessage(message);
}
