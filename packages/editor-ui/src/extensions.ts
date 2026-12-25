import type { SlideCanvas } from "@ptica/canvas";
import type { Color, Deck, Operation, PresetGeometry, SlideElement } from "@ptica/core/app-api";
import type { IconName } from "./editor-shell.ts";
import type { PropertyIconName } from "./icon-controls.ts";
import type { KeyListGroup } from "./key-list.ts";
import type { PanelSection } from "./panel-section.ts";

/** What every hook of a UI extension receives. Operations are made against the drawing form (canvas.editor.drawingDeck()). */
export interface EditorUiContext {
  readonly canvas: SlideCanvas;
  /**
   * Store operations made against the drawing form and apply them as one undo step. Make them from the document that run
   * receives, which is the current one: the element that a panel was drawn from can be older, since the panel does not draw
   * itself again while the person types in it. Edits in a row with the same mergeKey are one step.
   */
  edit(run: (deck: Deck) => Operation[], label: string, mergeKey?: string): void;
  /** Selects an element and opens a section of its format panel, where the keyboard goes. */
  showSection(elementId: string, sectionId: string): void;
  /** Selects an element and opens its data under the canvas, where the keyboard goes (see EditorUiExtension.data). */
  openData(elementId: string): void;
  /**
   * The part of a selected element that the person chose with one more press on it, such as a series of a chart: the
   * data-part of what the renderer drew there. undefined while the whole element is chosen.
   */
  part(elementId: string): string | undefined;
}

/** What the area of the data gives to what an extension puts into it. */
export interface EditorUiDataContext extends EditorUiContext {
  /** Says something about the data in a line above it, such as what could not be read. undefined takes it away. */
  say(text: string | undefined): void;
}

/** An action on the data of an element. */
export interface EditorUiDataAction {
  label: string;
  /** Why it cannot be used now, in the words of the person. */
  reason?: string | undefined;
  run(): void;
}

export interface EditorUiDataMenuItem extends EditorUiDataAction {
  icon: PropertyIconName;
}

/** The data of an element while the person edits it. */
export interface EditorUiDataView {
  /** Shows the element as it is now. The editor calls it after each change of the document. */
  update(element: SlideElement): void;
  /** Gives the focus to the place in the data where the person is. */
  focus(): void;
  /** Buttons above the data, beside 完了. The editor asks for them again after each change of the document. */
  buttons?(): readonly EditorUiDataAction[];
  /** A menu beside the buttons, which a right click on the data opens too. null separates the items around it. */
  menu?: { readonly label: string; items(): readonly (EditorUiDataMenuItem | null)[] };
  dispose?(): void;
}

/** An action in a menu of the toolbar. */
export interface EditorUiMenuItem {
  label: string;
  title?: string;
  /** Show the item only when this returns true. The editor asks when it opens the menu. */
  available?(ui: EditorUiContext): boolean;
  run(ui: EditorUiContext): void;
}

/** A tool of the toolbar with a menu of things to insert, such as the kinds of charts, each with a picture. */
export interface EditorUiToolbarMenu {
  /** Names the tool and what it inserts, such as グラフ. */
  label: string;
  icon: IconName;
  available?(ui: EditorUiContext): boolean;
  /** The value and the name of each thing. */
  items: readonly (readonly [string, string])[];
  /** How many of them show until the person asks for the others. Default: all of them. */
  first?: number;
  /** The pictures show above the names, in this many columns. */
  columns: number;
  picture(value: string, doc: Document): Node;
  /** Gives the person the thing to put on the slide, with SlideCanvas.place. */
  insert(value: string, ui: EditorUiContext): void;
}

/**
 * A control in the bubble beside a selected element. It runs something, or opens a list of options or the color picker. The editor asks for the
 * controls again after each change, and keeps the button of an ID while its text or its options change.
 */
export interface EditorUiBubbleControl {
  /** Unique among the controls that the extension declares for the element. */
  id: string;
  /** Names the control. */
  label: string;
  icon?: IconName;
  /** What the button shows in place of the label, such as the option that holds. */
  text?: string;
  /** Why the control cannot be used now, in the words of the person. */
  reason?: string;
  run?(): void;
  options?: {
    value: string;
    /** The value and the name of each option. */
    items: readonly (readonly [string, string])[];
    /** A picture for each option, beside its name. */
    picture?(value: string, doc: Document): Node;
    /** Shows the pictures above their names, in this many columns. */
    columns?: number;
    choose(value: string): void;
  };
  /** Fills a popover with fields, as the sections of the panel do, and again after each change while it is open. */
  render?(host: HTMLElement): void;
  /** Opens the color picker, and shows the color on the button. */
  color?: {
    value: Color;
    /** change makes the new color of the one that the document has. */
    choose(change: (color: Color) => Color): void;
  };
}

/**
 * A part of the standard UI. An extension's ./ui entry carries its parts in its bundle for createEditorSdk, and the
 * parts edit the document only through the canvas.
 */
export interface EditorUiExtension {
  /** Unique among the editor's UI extensions. With customElement, the ID of the element's extension. */
  id: string;
  label: string;
  /**
   * The custom element that the parts are for, by the version of the data that they edit. The SDK must register the element
   * at this version.
   */
  customElement?: { readonly version: number };
  /**
   * What inserts the extension's content, in the menu そのほか at the end of the toolbar. Give the person the thing to put on
   * the slide with SlideCanvas.place. The label names the thing alone, such as KPIカード.
   */
  insert?: EditorUiMenuItem;
  /**
   * The sections of the format panel for an element, above the ones that the editor adds: the text, the position and the
   * alternative text. The editor asks for them again after each change. With customElement, it asks for those elements
   * alone. Without it, it asks for every basic element: return undefined for one that is not of the extension.
   */
  sections?(element: SlideElement, ui: EditorUiContext): readonly PanelSection[] | undefined;
  /**
   * The IDs of the built-in sections that an element does not have, since the extension decides what they change, such as
   * "arrange" for an item that the layout of its group places. parent is the group that holds the element.
   */
  hiddenSections?(element: SlideElement, parent: SlideElement | undefined): readonly string[] | undefined;
  /**
   * The controls that come first in the bubble beside an element of the extension: one to three, the most used first. With
   * customElement, the editor asks for those elements alone. Without it, it asks for every basic element: return undefined
   * for one that is not of the extension.
   */
  bubble?(element: SlideElement, ui: EditorUiContext): readonly EditorUiBubbleControl[] | undefined;
  /**
   * The data of an element, such as the values of a chart, which the person edits in an area under the canvas while the slide
   * above shows the result. It opens with a double click on the element and with openData, and ends with Escape, 完了 or a
   * press outside the element. Only for custom elements that are not interactive.
   */
  data?: { open(host: HTMLElement, element: SlideElement, ui: EditorUiDataContext): EditorUiDataView };
  /**
   * Why an element shows nothing on the slide, and what to do. It shows in the place of the element while the slide is
   * edited. error is what the renderer of the element reported for its data as it is.
   */
  emptyReason?(element: SlideElement, error: unknown): string | undefined;
  /** What to call an element, such as SmartArt, or undefined. A custom element uses label. */
  elementLabel?(element: SlideElement): string | undefined;
  /**
   * What an element shows in a few words, such as the title of a chart, or undefined. A screen reader reads it after the
   * name of the element, unless the element has an alternative text.
   */
  elementContent?(element: SlideElement): string | undefined;
  /** Drawing tools below the shapes of the shape menu. */
  shapeMenu?: readonly EditorUiMenuItem[];
  /** The geometries that the shape gallery offers besides the basic ones. */
  geometries?(ui: EditorUiContext): readonly PresetGeometry[];
  /** The keys of the extension's own tools, for the key list. Give the keys that the tool matches, such as those of a KeyTable. */
  keys?(ui: EditorUiContext): readonly KeyListGroup[];
  /** Tools with a menu, after those of the editor. */
  toolbarMenus?: readonly EditorUiToolbarMenu[];
}
