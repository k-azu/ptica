import type { Operation, TableCell, TableElement, TableRange } from "@ptica/core/app-api";
import type { CanvasChangeKind, SlideCanvas, SlideCanvasOptions } from "./slide-canvas.ts";

/** What the canvas modules read from the text being edited. */
export interface EditingText {
  readonly busy: boolean;
  readonly elementId: string;
  readonly cellId: string | undefined;
  readonly textSlot: string | undefined;
  readonly selection: { readonly anchor: number; readonly focus: number };
}

/** Canvasの内部モジュールだけが使う接続。パッケージの外へ公開しない。 */
export interface CanvasInternals {
  readonly canvas: SlideCanvas;
  readonly doc: Document;
  readonly root: HTMLElement;
  /** スライドを描く要素。 */
  readonly element: HTMLElement;
  readonly options: SlideCanvasOptions;
  readonly translate: (text: string) => string;
  /** Tell the canvas subscribers about a change. During a change of the state, after the state is shown. */
  notify(change: CanvasChangeKind): void;
  /** Run changes as one: the canvas shows the final state and notifies once. */
  batch<T>(run: () => T): T;
  /** Run work that needs the DOM of the new state once the canvas has drawn it. */
  afterCommit(run: () => void): void;
  commit(operations: Operation[], label: string, mergeKey?: string): boolean;
  render(): void;
  el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K];
  selectedTable(): { table: TableElement; range: TableRange } | undefined;
  selectedCells(table: TableElement): TableCell[];
  setStatus(text: string, error?: boolean): void;
  /** 文書を差し替えるたびに増える番号。読み込み中に文書が切り替わったことを見つける。 */
  documentGeneration(): number;
  /** The document can be edited from the canvas: it is not disposed, shows no proposal, and no text is being composed. */
  editable(): boolean;
  /** The text being edited, or null. */
  editing(): EditingText | null;
  /** The element of the shown slide that contains id: id itself, or the group it is in. */
  topLevelId(id: string): string;
  /** Moves the selected elements by CSS pixels on the screen, as the arrow keys do. */
  nudge(dx: number, dy: number): void;
  /** Inserts dropped or pasted image files on the slide and into the picture placeholder selected at the call. */
  insertImages(files: readonly File[]): Promise<void>;
}
