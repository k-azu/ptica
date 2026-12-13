// The state that a host reads from SlideCanvas, and the facets that group its features.

import type {
  Color,
  Paragraph,
  TableBorder,
  TableBorderTarget,
  TableCell,
  TableElement,
  TableRange,
  TextBody,
  TextFormat,
  TextStylePatch,
  TextTarget,
} from "@ptica/core/app-api";
import type { RenderOptions } from "@ptica/renderer/adapter";
import type { outputPreparedDocument, outputSlideInspection, PrintOptions } from "./canvas-output.ts";

/** A range of cells in a table, from the anchor cell to the focus cell. */
export interface CanvasCellRange {
  readonly tableId: string;
  readonly anchor: string;
  readonly focus: string;
}

/** ルーラーとグリッド線の表示。文書には保存しない。 */
export interface ViewGuides {
  rulers: boolean;
  grid: boolean;
  snapToGrid: boolean;
  /** グリッドの間隔（EMU）。 */
  gridSpacing: number;
}

/**
 * What the canvas is doing. Modes exclude each other: selecting, editing text, cropping an image, editing the vertices
 * of a shape, interacting with a custom element, or lending the input to a drawing tool.
 */
export type CanvasMode =
  | { readonly kind: "select" }
  | {
      readonly kind: "text";
      readonly elementId: string;
      readonly cellId?: string;
      readonly textSlot?: string;
      /** The selection in the text, as positions in it. */
      readonly selection: { readonly anchor: number; readonly focus: number };
      /** Text is being composed with an input method. */
      readonly composing: boolean;
    }
  | { readonly kind: "crop" | "vertices" | "custom"; readonly elementId: string }
  | { readonly kind: "draw" };

/** The pointer gesture in progress: a move of elements, a drag of a handle, a marquee or a range of table cells. */
export type CanvasGesture = "move" | "resize" | "marquee" | "cells";

/** The state of the canvas that a host reads. The same object until the state changes, so hosts can compare it. */
export interface CanvasState {
  /**
   * The shown slide, or null when the document has no slides. While a proposal is shown, a slide of the proposed
   * document. `shownDeck().slides[slideIndex].id === slideId` holds.
   */
  readonly slideId: string | null;
  readonly slideIndex: number;
  /** The slides selected in the slide list, in the order of the document. */
  readonly slides: { readonly ids: readonly string[]; readonly anchor: string | null };
  /** The selected elements of the shown slide. */
  readonly selection: readonly string[];
  readonly cells: CanvasCellRange | null;
  readonly mode: CanvasMode;
  /** The format brush: "once" pastes the copied format once, "sticky" until it is released. */
  readonly brush: "once" | "sticky" | null;
  /** The proposal shown in place of the document. */
  readonly proposal: { readonly id: string; readonly label: string } | null;
  readonly gesture: CanvasGesture | null;
  /** Text is being composed with an input method, or a composition just ended. */
  readonly busy: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly view: { readonly zoom: number; readonly fit: boolean; readonly guides: Readonly<ViewGuides> };
}

/** The text of the selected elements, or the text being edited. */
export interface CanvasTextApi {
  /**
   * Formats the text: the selected range while text is edited, or else the whole text of the selected elements.
   * anchor sets the vertical position of the text in its box.
   */
  format(style: TextStylePatch, paragraph?: Partial<Omit<Paragraph, "inlines" | "endStyle">>, anchor?: TextBody["anchor"]): void;
  /** Changes every color of the text, as for a theme color picked again. */
  formatColor(map: (color: Color) => Color): void;
  /** The format of the selected text. While typing, the format of the next character. null when there is no text. */
  currentFormat(): TextFormat | null;
  /** The text that format and formatColor change. */
  targets(): TextTarget[];
  /** Sets the selection in the text being edited. */
  setSelection(anchor: number, focus: number): void;
  /** Gives the focus and the selection back to the text being edited, as after a field of a panel was used. */
  focus(): void;
  /** The paragraph level that editing a placeholder of a layout or master changes. */
  designLevel(id: string): number;
  setDesignLevel(id: string, level: number): void;
}

/** Tables on the shown slide. */
export interface CanvasTableApi {
  /** Inserts a table on the shown slide and selects it. */
  insert(rows?: number, columns?: number): void;
  /** The selected range of cells in the table, if any. */
  range(table: TableElement): TableRange | undefined;
  /** The range that formatting changes: the selected cells, or else the whole table. */
  formatRange(table: TableElement): TableRange;
  setCellStyle(
    tableId: string,
    props: Partial<Pick<TableCell, "fill" | "borders">> | ((cell: TableCell) => Partial<Pick<TableCell, "fill" | "borders">>),
  ): void;
  setBorders(tableId: string, target: TableBorderTarget, border: TableBorder): void;
  /** The heights of the rows as drawn, in EMU, by row id. */
  measure(table: TableElement): Record<string, number>;
}

/** How the canvas shows the slide on the screen. */
export interface CanvasViewApi {
  /** Elements to place on the screen. They may move out of the canvas root, next to host UI. */
  readonly layout: { surface: HTMLElement; marqueeLayer: HTMLElement; status: HTMLElement };
  /** The width, in CSS pixels, at which a slide shows at a zoom of 1. */
  readonly width: number;
  setZoom(value: number | "fit"): void;
  /** Leave room for host UI that covers the canvas surface. The canvas keeps the insets until they are set again. */
  setInsets(insets: CanvasViewportInsets): void;
  setGuides(guides: Partial<ViewGuides>): void;
  /** Draws the slide again, as after the host changed what the renderers draw. */
  refresh(): void;
  renderOptions(): RenderOptions;
  /** The element on the screen that shows an element of the slide, to place host UI next to it. */
  elementAnchor(id: string): HTMLElement | null;
  /** Where the move handle of the selection is on the screen. */
  moveHandleRect(): DOMRect | undefined;
}

/** Space, in CSS px, that host UI covers at an edge of the canvas surface. */
export interface CanvasViewportInsets {
  /** The canvas adds this much space below the slide, so that the bottom of the slide can scroll out from under it. */
  bottom?: number;
}

/** PDF, print and pictures of the document as the canvas draws it. Each output uses the document it started with. */
export interface CanvasOutputApi {
  exportPdf(width?: number): Promise<Uint8Array>;
  print(options?: PrintOptions): Promise<void>;
  createPrintDocument(options?: PrintOptions): Promise<string>;
  /** A PNG picture of a slide, the shown one by default. */
  renderSlidePng(slideId?: string, width?: number): Promise<Uint8Array>;
  /** Text that overflows its box and elements outside the slide, the shown slide by default. */
  inspectSlide(slideId?: string): ReturnType<typeof outputSlideInspection>;
  /** Selects the elements that inspectSlide finds on the shown slide and names them on the status line. */
  showInspection(): void;
  /** The document with the measured text layout, ready to save. */
  prepareDocument(): ReturnType<typeof outputPreparedDocument>;
}
