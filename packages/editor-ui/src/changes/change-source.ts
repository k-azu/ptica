// What the editor shows of the changes that agents made. The host keeps the changes and gives them as plain data, so a
// host whose document lives in another process posts the same data to its view.

import type { ChangePart, Deck, Operation, Slide } from "@ptica/core/app-api";

/** What an agent changed for one request, with what the document says about each part of it. */
export interface EditorChange {
  id: string;
  title: string;
  /** The words of the person that asked for it. */
  request?: string;
  /** What the agent says it did. */
  summary?: string;
  parts: readonly ChangePart[];
}

export interface EditorChangePart extends ChangePart {
  /** The edit that takes the part back from the document. Empty when the part is not in it. */
  operations: readonly Operation[];
  /** The slides of a part that is no longer in the document which the document does not have, for their names. */
  gone: readonly Slide[];
}

/** A change beside the document, which the editor compares with what taking back each part would leave. */
export interface EditorChangeComparison extends EditorChange {
  /** The document that the operations of the parts apply to. */
  deck: Deck;
  parts: readonly EditorChangePart[];
}

export interface EditorChangeEvent {
  /** The change that an agent just wrote, with the slides whose content it changed. Undefined when the document changed in another way. */
  arrived?: { id: string; slides: readonly string[] };
}

/** The changes of the document that is open. The editor asks for them again after each event, and never keeps them. */
export interface EditorChangeSource {
  /** The changes, the one written last first. */
  list(): readonly EditorChange[] | Promise<readonly EditorChange[]>;
  /** Undefined when the document has no such change any more. */
  compare(id: string): EditorChangeComparison | undefined | Promise<EditorChangeComparison | undefined>;
  /**
   * Takes a change back, whole or only the parts with the given keys, as one step of the document's undo history. A
   * change that is no longer in the document stays as it is.
   */
  takeBack(id: string, keys?: readonly string[]): unknown;
  /** Tells when an agent writes, and when the document changes. Returns a function that ends it. */
  subscribe(listener: (event: EditorChangeEvent) => void): () => void;
}
