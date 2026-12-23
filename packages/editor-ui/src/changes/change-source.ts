// What the editor shows of the changes that agents made. The host keeps the changes and gives them as plain data, so a
// host whose document lives in another process posts the same data to its view.

import type { ChangePart, Deck } from "@ptica/core/app-api";

/** What an agent changed for one request, with what the document says about each part of it. */
export interface EditorChange {
  id: string;
  version: number;
  latest: boolean;
  /** Undo took the change out of the document. */
  undone: boolean;
  title: string;
  /** The words of the person that asked for it. */
  request?: string;
  /** What the agent says it did. */
  summary?: string;
  parts: readonly ChangePart[];
}

/** The snapshots immediately before and after one uninterrupted run. */
export interface EditorChangeComparison extends EditorChange {
  before: Deck;
  deck: Deck;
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
  /** Run ordinary Undo only if the document is still at this version. */
  undoLatest?(version: number): boolean | Promise<boolean>;
  /** Tells when an agent writes, and when the document changes. Returns a function that ends it. */
  subscribe(listener: (event: EditorChangeEvent) => void): () => void;
}
