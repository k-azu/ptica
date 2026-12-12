import type { Operation, TableCell, TableElement } from "@ptica/core/engine";
import type { CanvasChange, CanvasChrome, SlideCanvas, SlideCanvasOptions } from "./slide-canvas.ts";

/** Canvasの内部モジュールだけが使う接続。パッケージの外へ公開しない。 */
export interface CanvasInternals {
  readonly canvas: SlideCanvas;
  readonly doc: Document;
  readonly root: HTMLElement;
  /** スライドを描く要素。 */
  readonly element: HTMLElement;
  readonly options: SlideCanvasOptions;
  readonly translate: (text: string) => string;
  chrome(): CanvasChrome;
  /** Tell the canvas subscribers about a change. */
  notify(change: CanvasChange): void;
  commit(operations: Operation[], label: string, mergeKey?: string): boolean;
  render(orderOnly?: boolean): void;
  el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K];
  selectedTable(): { table: TableElement; range: import("@ptica/core/engine").TableRange } | undefined;
  selectedCells(table: TableElement): TableCell[];
  setStatus(text: string, error?: boolean): void;
  /** 文書を差し替えるたびに増える番号。読み込み中に文書が切り替わったことを見つける。 */
  documentGeneration(): number;
}
