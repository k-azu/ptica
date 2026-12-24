import type { SlideCanvas } from "@ptica/canvas";
import type { CustomElement } from "@ptica/core";
import type { Deck, Operation, PresetGeometry, SlideElement } from "@ptica/core/app-api";
import type { IconName } from "./editor-shell.ts";
import type { InspectorTab } from "./inspector-parts.ts";
import type { KeyListGroup } from "./key-list.ts";

/** What every hook of a UI extension receives. Operations are made against the drawing form (canvas.editor.drawingDeck()). */
export interface EditorUiContext {
  readonly canvas: SlideCanvas;
  /**
   * Store operations made against the drawing form and apply them as one undo step. Make them from the document that run
   * receives, which is the current one: the element that a panel was drawn from can be older, since the panel does not draw
   * itself again while the person types in it.
   */
  edit(run: (deck: Deck) => Operation[], label: string): void;
  /** Select an element and open a tab of the format panel. */
  selectTab(elementId: string, tab: string): void;
}

/** Sections or a tab that a UI extension adds to the format panel of basic elements (shapes, images, tables, groups). */
export interface EditorUiElementTab {
  /** A built-in tab ID (style, text, arrange) adds sections to that tab: before the built-in ones in style, after them in text and arrange. Another ID adds a tab. */
  tab: InspectorTab;
  when(element: SlideElement): boolean;
  render(host: HTMLElement, element: SlideElement, ui: EditorUiContext): void;
}

/** How the format panel shows an element whose parent decides part of it, such as an item of a SmartArt group. */
export interface EditorUiElementScope {
  /** Parts placed before the tabs, such as a button back to the parent. */
  header?(host: HTMLElement, ui: EditorUiContext): void;
  /** Hide the style tab, for an item whose parent decides its format. */
  hideStyle?: boolean;
  /** Hide the arrange tab, for an item whose parent's layout places it. */
  hideArrange?: boolean;
}

/** An action in a menu or the toolbar. */
export interface EditorUiMenuItem {
  label: string;
  title?: string;
  /** Show the item only when this returns true. The editor asks when it opens and after each document replacement. */
  available?(ui: EditorUiContext): boolean;
  run(ui: EditorUiContext): void;
}

export interface EditorUiToolbarMenu {
  label: string;
  icon: IconName;
  available?(ui: EditorUiContext): boolean;
  render(host: HTMLElement, ui: EditorUiContext): void;
}

/** The format panel of the custom elements of one extension. */
export interface EditorUiCustomElement {
  /** The data version that the panel edits. The SDK must register the element at this version. */
  version: number;
  /** The tabs of the panel. The editor adds the common arrange tab after them. Default: one style tab. */
  tabs?: readonly InspectorTab[];
  /** Fill the tabs. host is the first tab. Return a function to release what the panel holds. */
  properties(
    host: HTMLElement,
    element: CustomElement,
    ui: EditorUiContext,
    tabs: Readonly<Record<string, HTMLElement>>,
  ): (() => void) | undefined;
}

/**
 * A part of the standard UI. An extension's ./ui entry carries its parts in its bundle for createEditorSdk, and the
 * parts edit the document only through the canvas.
 */
export interface EditorUiExtension {
  /** Unique among the editor's UI extensions. With customElement, the ID of the element's extension. */
  id: string;
  label: string;
  customElement?: EditorUiCustomElement;
  /** A toolbar button that inserts the extension's content. */
  insert?: EditorUiMenuItem;
  /** Sections or tabs in the format panel of basic elements. */
  elementTabs?: readonly EditorUiElementTab[];
  /** Change how the format panel shows an element by its parent, or undefined when the extension does not. */
  elementScope?(element: SlideElement, parent: SlideElement | undefined): EditorUiElementScope | undefined;
  /** The name of an element in the scope bar, such as SmartArt, or undefined. A custom element uses label. */
  elementLabel?(element: SlideElement): string | undefined;
  /** Items of the shape menu, such as a drawing tool or a diagram to insert. */
  shapeMenu?: readonly EditorUiMenuItem[];
  /** The geometries that the shape gallery offers besides the basic ones. */
  geometries?(ui: EditorUiContext): readonly PresetGeometry[];
  /** The keys of the extension's own tools, for the key list. Give the keys that the tool matches, such as those of a KeyTable. */
  keys?(ui: EditorUiContext): readonly KeyListGroup[];
  /** Menus at the end of the toolbar. */
  toolbarMenus?: readonly EditorUiToolbarMenu[];
}
