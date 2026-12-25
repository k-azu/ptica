// The one connection between SlideCanvas and its internal modules. Each module takes the part it uses as a Pick of
// CanvasHost, so a reader sees what a module may read and change, and no module depends on SlideCanvas. SlideCanvas
// builds one host and passes it to every module. The package does not export it.
import type { Deck, Editor, Frame, Operation, TableCell, TableElement, TableRange, TextStylePatch, TextTarget } from "@ptica/core/app-api";
import type { ImageStore } from "@ptica/document";
import type { RenderOptions, SlideView } from "@ptica/renderer/adapter";
import type { CanvasChangeKind, CanvasMessage, ShapePoint, SlideCanvasOptions, ViewGuides } from "./canvas-api.ts";
import type { CanvasClipboard } from "./canvas-clipboard.ts";
import type { CanvasInsertion } from "./canvas-insertion.ts";
import type { CanvasPointer } from "./canvas-pointer.ts";
import type { CanvasPoints } from "./canvas-points.ts";
import type { CanvasPreview } from "./canvas-preview.ts";
import type { CanvasModel, CellRange, FormatBrush, ModeState, ModeTarget } from "./canvas-state.ts";
import type { MenuItem } from "./context-menu.ts";

/**
 * What the modules read of the text being edited. It is narrower than TextEditing so that the declarations of the
 * package name no internal entry point.
 */
interface EditingText {
  readonly busy: boolean;
  readonly elementId: string;
  readonly cellId: string | undefined;
  readonly textSlot: string | undefined;
  readonly range: { readonly from: number; readonly to: number };
  placeCaretAt(clientX: number, clientY: number): void;
  /** Puts text from elsewhere in place of the selected text, with the format that its HTML has. */
  paste(content: { html?: string; text: string }): void;
}

/** Where images go. */
export interface ImagePlace {
  /** The image or the picture placeholder that takes the first file. By default the selected placeholder does, and null is for none. */
  readonly into?: string | null | undefined;
  /** The middle of the first new image, in EMU on the slide. */
  readonly at?: { readonly x: number; readonly y: number } | undefined;
}

export interface CanvasHost {
  // -- The page

  readonly doc: Document;
  /** The root that the host gave the canvas. An event from inside it belongs to this canvas. */
  readonly root: HTMLElement;
  /** The scrolling area around the slide. */
  readonly surface: HTMLElement;
  /** The element that draws the slide at the zoom. It takes the keyboard focus of the canvas. */
  readonly slideElement: HTMLElement;
  /** The layer over the surface that holds the marquee and the find panel. */
  readonly marqueeLayer: HTMLElement;
  /** The drawn slide. */
  readonly stage: SlideView;
  /** Shows what a pointer gesture changes while it lasts. Drawing the state replaces it. */
  readonly preview: CanvasPreview;
  readonly options: SlideCanvasOptions;
  /** Translates text for the screen, as SlideCanvasOptions.translate. */
  translate(text: string): string;
  el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string): HTMLElementTagNameMap[K];

  // -- Reading the state

  readonly editor: Editor;
  readonly model: CanvasModel;
  /** The text being edited, the resource of the text mode, or null. */
  readonly editing: EditingText | null;
  /** The bytes of the images of the document, by asset id. */
  readonly images: ImageStore;
  /** The width in CSS pixels at which the slide shows at a zoom of 1. */
  readonly width: number;
  readonly zoom: number;
  readonly guides: ViewGuides;
  readonly disposed: boolean;
  /** A format was copied, so pasting a format can do something. */
  readonly formatCopied: boolean;
  /** Grows each time the canvas opens another document, so that work started before can tell. */
  readonly generation: number;
  /** Names the document that is open here, for the clipboard. */
  readonly documentKey: string;
  readonly pointer: CanvasPointer;
  readonly clipboard: CanvasClipboard;
  /** Puts new things on the slide, where the person says or in a free place. */
  readonly insertion: CanvasInsertion;
  /** The points of the freeform whose points are edited. */
  readonly points: CanvasPoints;
  /** The document as drawn. */
  shownDeck(): Deck;
  /** The document can be edited from the canvas: it is not disposed, no text is being composed, and no host locked editing. */
  editable(): boolean;
  /** EMU per CSS pixel of the slide at a zoom of 1. */
  emuPerPx(): number;
  renderOptions(): RenderOptions;
  /**
   * The element that a press on target selects: one of the group that the person is in, or else one on the slide, with
   * a group as a whole. With inside, it is one group deeper.
   */
  hit(target: EventTarget | null, inside?: boolean): string | undefined;
  /**
   * Outlines an element that a press would select, and nothing without an id. With `connects`, it also shows the points
   * that a drag draws a connector from.
   */
  outline(id: string | undefined, connects?: boolean): void;
  /**
   * The frames and handles of the selection as a document of a preview shows them. frame is the one around several
   * elements while they turn.
   */
  overlay(deck: Deck, frame?: Frame): HTMLElement[];
  /** The selected table and its range of cells, when the selection is one table with selected cells. */
  selectedTable(): { table: TableElement; range: TableRange } | undefined;
  selectedCells(table: TableElement): TableCell[];

  /** The kind of an element beside the selected ones and what it holds, in short, to choose it from a list. */
  describe(id: string): string;

  // -- Showing and telling

  /** Runs changes as one: the canvas shows the final state and notifies once. */
  batch<T>(run: () => T): T;
  /** Runs work that needs the DOM of the new state once the canvas has drawn it. */
  afterCommit(run: () => void): void;
  /** Tells the subscribers about a change once the state is shown, after the view. */
  notify(change: CanvasChangeKind): void;
  /** Draws everything again with the next flush. */
  render(): void;
  /** Space is held on the slide: a drag moves the view. */
  holdToPan(): void;
  /** Tells the person something once the canvas has drawn the current change, with what they can do about it at once. */
  showMessage(text: string, action?: CanvasMessage["action"]): void;
  /** Tells the person what could not be done, such as 「画像を読み込めませんでした」, and what to do next about the error. */
  showFailure(what: string, error: unknown, action?: CanvasMessage["action"]): void;
  /** The kind of pointer gesture in progress changed. */
  gestureChanged(): void;

  // -- Changing the state

  select(ids: readonly string[]): void;
  selectCells(range: CellRange | null): void;
  selectSlide(index: number): void;
  /** Shows the slide, the layout or the master with this ID. */
  show(id: string): void;
  /** Goes back from a layout or a master to the slide that showed before. */
  closeDesign(): void;
  /** Shows the next slide or the one before, or the next layout or master. Returns whether there is one to show. */
  showBeside(direction: 1 | -1): boolean;
  /** Replaces the selection of the slide list. The shown slide stays. */
  selectSlides(ids: readonly string[], anchor?: string): void;
  /** Takes the one step back that Escape takes. Returns false when there is nothing left to leave. */
  stepOut(): boolean;
  /** Scrolls no further than it takes to show the elements. */
  reveal(ids: readonly string[]): void;
  enterMode(target: ModeTarget): void;
  exitMode(kind?: ModeState["kind"]): void;
  /** Whether an element, or a cell of it, has a text that the person writes. */
  takesText(id: string, cellId?: string): boolean;
  /** Gives the focus to the text being edited, or else to the slide. */
  focus(): void;
  /** Selects positions in the text being edited, and gives it the focus. */
  selectText(anchor: number, focus: number): void;
  startEditing(id: string, options?: { point?: { x: number; y: number }; cellId?: string; textSlot?: string }): void;
  startCropping(id: string): void;
  /** The key that makes all edits of the cropping in progress one step of undo. */
  readonly croppingKey: string | undefined;
  /**
   * Starts the work on what an element holds: the input of a custom element, its data in the host, the cropping of an
   * image, or the choice of a picture for a placeholder. Returns false for an element without any of these.
   */
  open(id: string): boolean;
  startVertexEditing(id: string): void;
  /** Works on a point, a line or a curve of the freeform whose points are edited, or on none. */
  choosePoint(point: ShapePoint | null): void;
  setFormatBrush(brush: FormatBrush | null): void;
  copyFormat(): boolean;
  openFind(replace: boolean): void;
  /** Closes the search box and leaves the rest as it is. Returns false when it was not open. */
  dismissFind(): boolean;
  /** A command of the menu for what is selected, or undefined when it does not apply. */
  command(id: string): MenuItem | undefined;
  /** Opens the menu of what is selected, beside it. */
  openObjectMenu(): void;
  /** Gives a key to the plugins. Returns true when one took it. */
  keyDownPlugins(event: KeyboardEvent): boolean;

  // -- Editing the document

  /** Commits operations and tells the person of a failure. Returns whether the commit succeeded. */
  commit(operations: Operation[], label: string, mergeKey?: string): boolean;
  editStructure(run: () => Operation[], options: { label: string; keepSlides?: string[]; mergeKey?: string }): void;
  pasteFormat(target?: TextTarget): boolean;
  deleteSelection(): void;
  undo(): void;
  redo(): void;
  /** Moves the selected elements by CSS pixels on the screen, as the arrow keys do. */
  nudge(dx: number, dy: number): void;
  /** The text that formatText changes: the selected range while text is edited, or else the selected elements. */
  textTargets(): TextTarget[];
  formatText(style: TextStylePatch): void;
  /** Makes that text one step larger or smaller. Returns false without any. */
  stepTextSize(by: 1 | -1): boolean;
  /** Lets the person choose an image file and put it on the slide, or replaces the image replaceId with it. */
  chooseImage(replaceId?: string): void;
  /**
   * Inserts dropped or pasted image files. `into` takes the first one, by default the selected picture placeholder, and
   * null is for none. Without one, the first image goes to `at`, a point in EMU on the slide.
   */
  insertImages(files: readonly File[], place: ImagePlace): Promise<boolean>;
  /**
   * Pastes what is on the clipboard, near a point on the screen: without the format of its text for `plain`, and only a
   * table, as a new one, for `table`.
   */
  paste(options: { at?: { x: number; y: number } | undefined; plain?: boolean; table?: boolean; slides?: boolean }): Promise<void>;
}
