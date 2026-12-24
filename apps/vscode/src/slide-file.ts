import type { CustomDocument, Uri } from "vscode";
import { type DocumentView, type OpenDocument, post } from "./open-documents.ts";
import type { Unsaved } from "./slide-document.ts";

/**
 * What VS Code opens for a file. VS Code shows a view only once the custom document is there, and has a page of its own
 * for one that does not open, which says neither why nor what to do. So a file is there at once, and its document opens
 * while the views show the frame of the editor. A document that does not open leaves the views to tell of it.
 */
export class SlideFile implements CustomDocument {
  readonly uri: Uri;
  /** The panels that show the file, which are the views of its document once it opens. */
  readonly views = new Set<DocumentView>();
  /** The unsaved edits that VS Code kept, until a document has them or the person gives them up. */
  backupId: string | undefined;
  /** What the document opens with in place of the content of the file, which stays as it is until a save. */
  unsaved: Unsaved | undefined;
  onDispose: () => void = () => {};
  readonly #read: () => Promise<OpenDocument>;
  #model: OpenDocument | undefined;
  #opening: Promise<OpenDocument>;
  /** The openings run one after another, so that only one makes a document. */
  #last: Promise<void>;
  #disposed = false;

  constructor(uri: Uri, backupId: string | undefined, read: (file: SlideFile) => Promise<OpenDocument>) {
    this.uri = uri;
    this.backupId = backupId;
    this.#read = async () => {
      const model = await read(this);
      this.#model = model;
      if (this.#disposed) model.document.dispose();
      return model;
    };
    this.#opening = this.#read();
    this.#last = this.#settled();
  }
  get model(): OpenDocument | undefined {
    return this.#model;
  }
  /** The document, or why it does not open. */
  open(): Promise<OpenDocument> {
    return this.#opening;
  }
  /** Opens a document that did not open again, and lets the views look at how that went. */
  retry(): Promise<void> {
    this.#last = this.#last.then(async () => {
      if (this.#model || this.#disposed) return;
      this.#opening = this.#read();
      await this.#settled();
      for (const view of this.views) void post(view, { kind: "reopened" });
    });
    return this.#last;
  }
  #settled(): Promise<void> {
    return this.#opening.then(
      () => {},
      () => {},
    );
  }
  dispose(): void {
    this.#disposed = true;
    this.#model?.document.dispose();
    this.onDispose();
  }
}
