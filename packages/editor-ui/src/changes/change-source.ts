// What the editor shows of the changes that agents made. The host keeps the changes and gives them as plain data, so a
// host whose document lives in another process posts the same data to its view.

import type { ChangePart, Deck, ImageAsset } from "@ptica/core/app-api";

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

/** What a comparison calls its parts, where it does not show the change of an agent. */
export interface ComparisonWords {
  /** The name of the comparison for a screen reader. */
  name: string;
  before: string;
  now: string;
  /** In place of a slide that the side before, or the side now, does not have. */
  missingBefore: string;
  missingNow: string;
  /** In place of the cards when the versions do not differ. */
  none: string;
}

/** Two versions of the document side by side: the change of an agent, which has an ID, or what a host compares. */
export interface Comparison extends Pick<EditorChange, "title" | "request" | "summary" | "parts"> {
  id?: string;
  version?: number;
  before: Deck;
  deck: Deck;
  words?: ComparisonWords;
  /** The images of `deck`, where the document that is open does not have them. Works as `resolveAssetUrl` of the renderer. */
  imageUrl?: (asset: ImageAsset, embedded?: boolean) => string;
}

export interface EditorChangeEvent {
  /**
   * The change that an agent just wrote, with the slides whose content it changed. `elsewhere` is true when it also
   * changed what none of the slides holds, such as the theme, their order, or a slide that is gone. Undefined when the
   * document changed in another way.
   */
  arrived?: { id: string; slides: readonly string[]; elsewhere: boolean };
}

/** A file that a connection writes, by the path that the person reads. */
export interface ConnectionFile {
  path: string;
  /** Whether the file is there already. */
  exists: boolean;
}

/** How the person lets an agent reach the documents of the host. */
export interface AgentConnection {
  /** Whether an agent can reach them already. */
  connected(): boolean | Promise<boolean>;
  /** What {@link connect} would write now. The person sees it before. */
  files(): Promise<readonly ConnectionFile[]>;
  /** Writes the files, and tells the person what else they have to do. */
  connect(): Promise<void>;
  /** Tells when an agent may have been connected elsewhere. Returns a function that ends it. */
  subscribe(listener: () => void): () => void;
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
  /** Where a host can connect an agent itself, the editor offers that while none is connected. */
  readonly connection?: AgentConnection;
}
