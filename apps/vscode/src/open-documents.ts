// The documents open in the slide editor: each with its session, its images and the views that follow it. It uses no API
// of VS Code besides the messages to a panel, so tests run it with a view of their own.
import type { Deck } from "@ptica/extension-office/model";
import { DocumentSession, toolError } from "@ptica/host-tools";
import type * as vscode from "vscode";
import { documentSdk } from "./extensions.ts";
import { ImageTransfer } from "./image-transfer.ts";
import type { FileState, Snapshot, ToView } from "./protocol.ts";
import type { DocumentData, SlideDocument } from "./slide-document.ts";

/** A panel that shows a document, with what belongs to that panel alone. A document can have several side by side. */
export interface DocumentView {
  readonly panel: vscode.WebviewPanel;
  /** The origin of the edits that this view sent. It has them already, so the document does not send them back. */
  readonly origin: string;
  readonly transfer: ImageTransfer;
  /** Whether the view has opened the document. The promise also ends when the view closes before that. */
  readonly ready: { promise: Promise<void>; resolve(): void; done: boolean };
  /** The requests of the extension host that the view has not answered yet. */
  readonly requests: Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void }>;
}
let created = 0;
export function createView(panel: vscode.WebviewPanel): DocumentView {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => {
    resolve = done;
  });
  return {
    panel,
    origin: `view-${++created}`,
    transfer: new ImageTransfer(),
    ready: { promise, resolve, done: false },
    requests: new Map(),
  };
}
/** A slide document open in the slide editor, with its session and views. */
export interface OpenDocument {
  document: SlideDocument;
  session: DocumentSession;
  /**
   * The bytes of every image that a version of the document had while it is open. Taking a change back can bring in an
   * image that the current version does not use.
   */
  images: Record<string, Uint8Array>;
  /** Images read for a call or sent with an edit, until the call or the edit ends. A write takes those that it uses. */
  stagedImages: Record<string, Uint8Array>;
  readonly views: Set<DocumentView>;
}
/** The documents open in the slide editor, by URI. */
export const documents = new Map<string, OpenDocument>();

/** The view that the person works in, or else one that they see, or else any. */
export function viewInUse({ views }: Pick<OpenDocument, "views">): DocumentView | undefined {
  const all = [...views];
  return all.find(({ panel }) => panel.active) ?? all.find(({ panel }) => panel.visible) ?? all[0];
}

/** The bytes of the images of a version, from the document or staged for the write that makes the version. */
export function imagesFor(model: Pick<OpenDocument, "images" | "stagedImages">, deck: Deck): Record<string, Uint8Array> {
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

/**
 * A version for a session to start at. An agent can keep a version from before the document was closed or the window was
 * reloaded, and a session starts at another one each time, so that an edit written for the earlier session is refused.
 */
const firstVersion = () => Math.floor(Math.random() * 1e9);

/**
 * Opens a document in a session. Every write, of the person or of an agent, is one edit of VS Code's undo stack and
 * takes its images along, and the views hear of every change that they did not make.
 */
export function createModel(
  document: SlideDocument,
  { views = new Set(), initialVersion = firstVersion() }: { views?: Set<DocumentView>; initialVersion?: number } = {},
): OpenDocument {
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
    { initialVersion, reload: () => showVersion(model, document.data) },
  );
  model = {
    document,
    session,
    images: Object.assign(Object.create(null), document.data.images),
    stagedImages: Object.create(null),
    views,
  };
  session.editor.subscribe(({ version, operations, origin, restores }) => {
    // Only the view that the person works in goes to what an undo changed. The others stay where they are.
    const shows = restores !== undefined ? viewInUse(model) : undefined;
    for (const view of model.views) {
      if (origin === view.origin) continue;
      const images = view.transfer.take(model.images);
      const patch = { baseVersion: version - 1, version, operations, images, ...(view === shows && { restores: true }) };
      void post(view, { kind: "patch", patch });
    }
  });
  document.onRunEnd = () => session.changes.endRun();
  session.changes.subscribe(({ arrived }) => {
    for (const view of model.views) void post(view, { kind: "changes", ...(arrived ? { arrived } : {}) });
  });
  return model;
}

/** Show a version that undo, redo or a read of the file restored. A version that the session rejects is not shown. */
export function showVersion(model: OpenDocument, data: DocumentData): void {
  keepImages(model, data.images);
  if (model.session.ingest(data.deck).length) return;
  // The Editor told the views of nothing, and a snapshot also holds what is not in the document.
  for (const view of model.views) void post(view, { kind: "state", state: snapshot(model, view) });
}

function fileState(model: OpenDocument): FileState {
  const { conflict } = model.document;
  return {
    title: model.document.uri.path
      .split("/")
      .pop()!
      .replace(/\.ptica$/i, ""),
    dirty: model.document.isDirty,
    conflict: conflict
      ? { id: conflict.id, readable: conflict.file !== undefined, ...(conflict.changes ? { changes: conflict.changes } : {}) }
      : null,
  };
}
export function postFileState(model: OpenDocument): void {
  for (const view of model.views) void post(view, { kind: "file_state", ...fileState(model) });
}
/** Asks in the views what to do about a save that would have written over a change to the file. */
export function askAboutConflict(model: OpenDocument): void {
  postFileState(model);
  for (const view of model.views) void post(view, { kind: "save_refused" });
}
/** Tells in the views that the document has what another program wrote to the file. */
export function tellFileRead(model: OpenDocument): void {
  for (const view of model.views) void post(view, { kind: "file_read" });
}
export function snapshot(model: OpenDocument, view: DocumentView, resetImages = false): Snapshot {
  return {
    extensions: model.session.editor.extensions.capabilities(),
    ...fileState(model),
    deck: model.session.editor.deck,
    version: model.session.editor.version,
    images: view.transfer.take(model.images, resetImages),
  };
}
export function post({ panel }: DocumentView, message: ToView): Thenable<boolean> {
  return panel.webview.postMessage(message);
}
