// The state that a host reads from SlideCanvas, and the facets that group its features.

import type {
  Color,
  Editor,
  Fill,
  ImageElement,
  Operation,
  Paragraph,
  ShapeElement,
  SlideElement,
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
import type { ImageStore } from "@ptica/document";
import type { CustomRendererRegistry, DrawStaticImages, RenderOptions } from "@ptica/renderer/adapter";
import type { outputSlideInspection, PrintOptions } from "./canvas-output.ts";
import type { ClipboardContent } from "./clipboard.ts";
import type { MenuItem } from "./context-menu.ts";
import type { CanvasDocumentCodec } from "./document-codec.ts";
import type { CanvasPlugin } from "./plugins.ts";

/** An adjustment handle of a shape. x and y are in EMU from the top left of the shape before rotation and flips. */
export interface ShapeHandle {
  index: number;
  kind: "xy" | "polar" | "vertex";
  x: number;
  y: number;
  controls: readonly { axis: "x" | "y" | "radius" | "angle" }[];
  /** For a control point of a freeform, the handles of the points whose curve it bends. */
  anchors?: readonly number[];
}

/** Places the adjustment handles of shapes and turns a moved handle into operations. Points are in EMU within the shape. */
export interface ShapeAdjustments {
  handles(shape: ShapeElement): readonly ShapeHandle[];
  move(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[];
  /** Adds, bends and removes the points of a freeform. Without it, a person can only move them. */
  readonly points?: ShapePoints;
}

/** A line or a curve between two points of a freeform. d, x and y are in EMU within the shape. */
export interface ShapeSegment {
  index: number;
  /** Its outline as an SVG path. */
  d: string;
  /** Its middle. */
  x: number;
  y: number;
  curved: boolean;
  /** The handles of the points at its ends, and of its control points. */
  ends: readonly number[];
  controls: readonly number[];
}

/** A point of a freeform by its handle, or the line or curve between two points. */
export interface ShapePoint {
  readonly kind: "adjust" | "segment";
  readonly index: number;
}

/** Edits the points of a freeform. Without a place, an edit of a segment is about its middle. */
export interface ShapePoints {
  segments(shape: ShapeElement): readonly ShapeSegment[];
  add(shape: ShapeElement, segment: number, place?: { x: number; y: number }): { operations: Operation[]; handle: number };
  bend(shape: ShapeElement, segment: number, by: { x: number; y: number }, place?: { x: number; y: number }): Operation[];
  straighten(shape: ShapeElement, segment: number): Operation[];
  /** undefined when the freeform needs the point. */
  remove(shape: ShapeElement, handle: number): Operation[] | undefined;
}

/** A range of cells in a table, from the anchor cell to the focus cell. */
export interface CanvasCellRange {
  readonly tableId: string;
  readonly anchor: string;
  readonly focus: string;
}

/** Whether the rulers and the grid show. The document does not store them. */
export interface ViewGuides {
  rulers: boolean;
  grid: boolean;
  snapToGrid: boolean;
  /** The grid spacing, in EMU. */
  gridSpacing: number;
}

/**
 * What the canvas is doing. Modes exclude each other: selecting, editing text, cropping an image, editing the vertices
 * of a shape, interacting with a custom element, lending the input to a drawing tool, or choosing the place of a new thing.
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
  | { readonly kind: "crop" | "custom"; readonly elementId: string }
  | {
      readonly kind: "vertices";
      readonly elementId: string;
      /** What the person works on. */
      readonly point?: ShapePoint;
    }
  | { readonly kind: "draw" }
  /** tool is the kind of the thing that SlideCanvas.place got, "image", or the id of the extension of a custom element. */
  | { readonly kind: "place"; readonly tool: string };

/**
 * The pointer gesture in progress: a move of elements, a drag of a handle, a marquee, a range of table cells, or a press or
 * drag that puts a new thing on the slide.
 */
export type CanvasGesture = "move" | "resize" | "marquee" | "cells" | "place";

/** The state of the canvas that a host reads. The same object until the state changes, so hosts can compare it. */
export interface CanvasState {
  /**
   * The shown slide, or null when the document has no slides. `shownDeck().slides[slideIndex].id === slideId` holds,
   * except while `design` is set: slideId is the ID of a layout or a master then, and slideIndex is -1.
   */
  readonly slideId: string | null;
  readonly slideIndex: number;
  /**
   * Set while SlideCanvas.openDesign shows a layout or a master. backTo is the slide that closeDesign goes back to, or
   * null when the document has no slides.
   */
  readonly design: { readonly backTo: string | null } | null;
  /** The slides selected in the slide list, in the order of the document. None while a layout or a master is shown. */
  readonly slides: { readonly ids: readonly string[]; readonly anchor: string | null };
  /** The selected elements of the shown slide, layout or master. */
  readonly selection: readonly string[];
  readonly cells: CanvasCellRange | null;
  readonly mode: CanvasMode;
  /** The format brush: "once" pastes the copied format once, "sticky" until it is released. */
  readonly brush: "once" | "sticky" | null;
  readonly gesture: CanvasGesture | null;
  /** Text is being composed with an input method, or a composition just ended. */
  readonly busy: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly view: { readonly zoom: number; readonly fit: CanvasFit | null; readonly guides: Readonly<ViewGuides> };
}

/** The text of the selected elements, or the text being edited. */
export interface CanvasTextApi {
  /**
   * Formats the text: the selected range while text is edited, or else the whole text of the selected elements.
   * anchor sets the vertical position of the text in its box. The focus stays where it is. A control outside the canvas
   * that is done with it calls focus, so that the person goes on typing.
   */
  format(style: TextStylePatch, paragraph?: Partial<Omit<Paragraph, "inlines" | "endStyle">>, anchor?: TextBody["anchor"]): void;
  /** Changes every color of the text, as for a theme color picked again. */
  formatColor(map: (color: Color) => Color): void;
  /** The format of the selected text. While typing, the format of the next character. null when there is no text. */
  currentFormat(): TextFormat | null;
  /** The text that format and formatColor change. */
  targets(): TextTarget[];
  /**
   * The words between two positions of the text being edited, as the page has them now, to measure or to mark them. The
   * next drawing of the slide can replace them.
   */
  drawnRange(from: number, to: number): Range | undefined;
  /** Sets the selection in the text being edited, and gives it the focus. */
  setSelection(anchor: number, focus: number): void;
  /** Gives the focus and the selection back to the text being edited, as after a field of a panel was used. */
  focus(): void;
  /** The list level, from 0, whose format changes while a placeholder of a layout or master is selected. */
  designLevel(id: string): number;
  /** Chooses that level. A body placeholder without the level gets those up to it, in an undo step of its own. */
  setDesignLevel(id: string, level: number): void;
}

/** Tables on the shown slide. */
export interface CanvasTableApi {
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

/** The images of the document: their bytes, and choosing and inserting images. */
export interface CanvasImagesApi {
  /**
   * The bytes of the images of the document, by asset id. Read it to save the whole document. A host that adds an
   * image asset in its own transaction puts the bytes here before the transaction, and removes them if it fails.
   */
  readonly store: ImageStore;
  /** A copy of the bytes of an image. */
  bytes(id: string): Uint8Array | undefined;
  /**
   * Lets the person choose an image file and then its place on the slide, as SlideCanvas.place does. The file replaces the
   * image replaceId, or fills a selected picture placeholder, at once. While the canvas cannot edit (see
   * SlideCanvas.canExecute), it does nothing.
   */
  choose(replaceId?: string): void;
  /**
   * Lets the person choose an image and makes a fill of it that covers size, cropped. An SVG image fills with its PNG
   * fallback, since a fill in PPTX cannot hold SVG. target turns the fill into the operations that apply it. While the
   * canvas cannot edit, it does nothing.
   */
  chooseFill(size: { cx: number; cy: number }, target: (fill: Fill) => Operation[]): void;
  /**
   * Inserts an image file, or replaces the image replaceId with it. Without replaceId, a picture placeholder selected
   * when it is called takes the image, and otherwise the image goes in a free place of the slide shown then. One undo
   * removes the image and its asset.
   *
   * Resolves true when the image is in the document. Resolves false when the canvas cannot edit at the call, or when a
   * change while the file is read stops the insertion, such as another document or a moved placeholder; a message then
   * says why. Rejects when replaceId is neither an image nor a picture placeholder, or the file is not an image.
   */
  insert(file: File, replaceId?: string): Promise<boolean>;
  /** Sets the width and the crop of an image, keeping its aspect ratio. While the canvas cannot edit, does nothing. */
  setLayout(id: string, width: number, crop: ImageElement["crop"]): void;
}

/** A zoom that follows the size of the view: it shows the whole slide, or the whole width of the slide. */
export type CanvasFit = "fit" | "fit-width";

/** How the canvas shows the slide on the screen. */
export interface CanvasViewApi {
  /**
   * Elements to place on the screen. They may move out of the canvas root, next to host UI. status says what to do next
   * in a state other than the ordinary one, such as drawing or cropping, and is empty otherwise.
   */
  readonly layout: { surface: HTMLElement; marqueeLayer: HTMLElement; status: HTMLElement };
  /** The width, in CSS pixels, at which a slide shows at a zoom of 1. */
  readonly width: number;
  setZoom(value: number | CanvasFit): void;
  /** Zooms so that the selected elements fill the view. Does nothing while nothing is selected. */
  zoomToSelection(): void;
  /** Scrolls the surface, no further than it takes, to show elements of the shown slide. */
  reveal(ids: readonly string[]): void;
  /** Leave room for host UI that covers the canvas surface. The canvas keeps the insets until they are set again. */
  setInsets(insets: CanvasViewportInsets): void;
  setGuides(guides: Partial<ViewGuides>): void;
  /** Draws the slide again, as after the host changed what the renderers draw. */
  refresh(): void;
  renderOptions(): RenderOptions;
  /** The element on the screen that shows an element of the slide, to place host UI next to it. */
  elementAnchor(id: string): HTMLElement | null;
  /** Where the selection is on the screen, for host UI that must not cover it. undefined while nothing is selected. */
  selectionRects(): CanvasSelectionRects | undefined;
}

/** The selection in client coordinates: its frame, what it shows and the marks of its handles. */
export interface CanvasSelectionRects {
  readonly frame: DOMRect;
  /** The frame together with the texts that run out of it, with the line of the caret in the text being edited. */
  readonly shown: DOMRect;
  /** Whether the selection can turn, also while it shows no rotate handle, as while an image is cropped. */
  readonly turns: boolean;
  readonly rotateHandle?: DOMRect;
  /** The button under an empty text box that moves it. */
  readonly moveHandle?: DOMRect;
  /** The other handles. They can lie outside the frame, such as the one at the tip of a callout. */
  readonly handles: readonly DOMRect[];
}

/** Space, in CSS px, that host UI covers at an edge of the canvas surface. */
export interface CanvasViewportInsets {
  /**
   * The canvas adds this much space below the slide, so that the bottom of the slide can scroll out from under it, and
   * a slide that fits the view stays above it.
   */
  bottom?: number;
}

/** PDF, print and pictures of the document as the canvas draws it. Each output uses the document it started with. */
export interface CanvasOutputApi {
  /**
   * A PDF of the slides that a presentation shows, and with includeHidden of the hidden ones too. onProgress runs before
   * each slide, which it counts from 1.
   */
  exportPdf(
    width?: number,
    onProgress?: (current: number, total: number) => void,
    options?: Pick<PrintOptions, "includeHidden">,
  ): Promise<Uint8Array>;
  print(options?: PrintOptions): Promise<void>;
  createPrintDocument(options?: PrintOptions): Promise<string>;
  /** A PNG picture of a slide, the shown one by default. */
  renderSlidePng(slideId?: string, width?: number): Promise<Uint8Array>;
  /** A PNG picture of each slide that exportPdf takes with the same options. onProgress runs as there. */
  renderSlidePngs(
    width?: number,
    onProgress?: (current: number, total: number) => void,
    options?: Pick<PrintOptions, "includeHidden">,
  ): Promise<{ slideId: string; data: Uint8Array }[]>;
  /** Text that overflows its box and elements outside the slide, the shown slide by default. */
  inspectSlide(slideId?: string): ReturnType<typeof outputSlideInspection>;
  /**
   * Draws the static images of custom elements as the outputs of the canvas do, with the images drawn ahead. An export
   * that the canvas does not make, such as a PPTX, passes it as RenderOptions.drawStaticImages.
   */
  drawStaticImages: DrawStaticImages;
}

/** What the canvas tells the person, such as why an edit was refused. */
export interface CanvasMessage {
  kind: "info" | "error";
  /** Of a failure: what could not be done, and what to do next. */
  text: string;
  /**
   * What the text of a failure is made of, for a host with a text of its own and for a log: what could not be done, and
   * the error, with its code and its English message.
   */
  failure?: { what: string; error: unknown };
  /** What the person can do about it at once, such as choosing another file after a failure. */
  action?: { label: string; run: () => void };
}

/** What a drawing tool gets while it has the input (see SlideCanvas.startDrawing). */
export interface CanvasDrawingContext {
  /**
   * Aborts when the drawing is finished or canceled, another document opens, or the canvas is disposed. The tool then
   * removes its input and its preview.
   */
  signal: AbortSignal;
  canvas: HTMLElement;
  surface: HTMLElement;
  size: { cx: number; cy: number };
  finish(element: SlideElement, label: string): void;
  cancel(): void;
}

export interface SlideCanvasOptions {
  adjustments?: ShapeAdjustments;
  configureRendering?: (options: RenderOptions) => RenderOptions;
  documentCodec?: CanvasDocumentCodec;
  plugins?: readonly CanvasPlugin[];
  onPluginError?: (id: string, error: unknown) => void;
  customRenderers?: CustomRendererRegistry;
  /**
   * Draw the static images of custom elements ahead while the user pauses, so that outputs such as a PDF or a PPTX draw
   * only the elements changed since. It takes work from the page, so turn it on in a host that offers those outputs.
   */
  drawStaticImagesAhead?: boolean;
  /**
   * Translates text before the menu, the status line, a message, the find panel, the handles or the prompts of empty
   * placeholders show it. A sentence with values comes whole.
   */
  translate?: (text: string) => string;
  /** The default context menu: false shows none, and a function changes its items. */
  contextMenu?: false | ((items: (MenuItem | null)[]) => (MenuItem | null)[]);
  /**
   * Opens what the host has for the content of an element, on a double click. Returns whether it did. Otherwise the double
   * click edits the text of the element, as without this.
   */
  openElement?: (id: string) => boolean;
  /**
   * What a screen reader reads of an element that the canvas cannot read itself: its kind, such as グラフ, and what it
   * shows, such as the title of the chart. The canvas has words of its own for what is left out, and the alternative text
   * of the element comes before its content. The canvas asks again only when the element changes.
   */
  describeElement?: (element: SlideElement) => { readonly kind?: string | undefined; readonly content?: string | undefined };
  /** Shows a message to the person. Without it, the status line of the canvas shows the message until the next change. */
  onMessage?: (message: CanvasMessage) => void;
  /** false turns off the default find panel and Ctrl/⌘+F and H. A host can build its own with findText and the like. */
  findPanel?: boolean;
  /** The document of record. The app creates it, and the canvas does not dispose of it. */
  editor: Editor;
  /** The bytes of the image assets, by asset id. The app owns it, and inserted images go into it. See createImageStore. */
  images?: ImageStore;
  /** The width at which the slide is drawn, in CSS pixels. */
  width?: number;
  /** The name of the document shown in the header. */
  title?: string;
  /** Fit the slide to the editing area at first. The size of the document does not change. */
  fitToViewport?: boolean;
  /** Writes to the system clipboard for the host. Without it, the canvas uses the browser API. */
  writeClipboard?: (content: ClipboardContent) => Promise<void>;
}

/**
 * What changed when the canvas notifies its subscribers. Each notification carries the state of its round in state.
 * One public call, one DOM event or one change of the document from elsewhere sends at most one view change, after the
 * canvas shows the final state: first replace, then the document changes for plugins, then view, then
 * layout.
 *
 * A subscriber may change the canvas while it is notified. The change applies at once, so canvas.state shows it, and
 * its notification comes after every subscriber has had the current one. During a notification, canvas.state may
 * therefore be newer than change.state.
 * - view: the canvas showed the current state again: the document, the slide or the selection changed.
 *   orderOnly means that only the order of the slides changed, so the slide itself was not drawn again. dragging means
 *   that a drag of elements, handles or table cells is in progress: a panel that rebuilds its fields can wait for the
 *   change that ends it.
 * - text-selection: the selection in the text being edited changed.
 * - state: other state that a host may show changed, such as the format brush.
 * - layout: the zoom or the space around the slide changed, so the slide moved on the screen, or the search box opened
 *   or closed over it.
 * - replace: the canvas opened another document with setDocument. preserveView means that it kept the slide and the
 *   selection; imagesChanged means that image bytes changed. A view change follows.
 * - find-match: the search moved to a match, found none or closed. notes is the place of the match in the text of the
 *   speaker notes of the current slide, which the canvas does not show, or null for anything else. closed with notes means
 *   that the person closed the search there: the host gives the keyboard to the notes and selects that place in them.
 */
export type CanvasChange = CanvasChangeKind & { readonly state: CanvasState };

/** A change without the state that a notification adds to it. */
export type CanvasChangeKind =
  | { kind: "view"; orderOnly: boolean; dragging: boolean }
  | { kind: "text-selection" }
  | { kind: "state" }
  | { kind: "layout" }
  | { kind: "replace"; preserveView: boolean; imagesChanged: boolean }
  | { kind: "find-match"; notes: { readonly from: number; readonly to: number } | null; closed?: true };
