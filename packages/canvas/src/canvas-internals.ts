import type { Operation, TableCell, TableElement, TableRange } from "@ptica/core/app-api";
import type { CanvasChangeKind, SlideCanvas, SlideCanvasOptions } from "./slide-canvas.ts";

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
}
