// How the packages released with the renderer find and prepare what it drew: the node of an element, a table cell, a
// text box and the parts of text that take no input. The class names and data attributes stay inside the renderer.

/** Which text of a drawn element: its own text, the text of a table cell, or a named text slot of a custom element. */
interface DrawnTextPlace {
  readonly cellId?: string | undefined;
  readonly textSlot?: string | undefined;
}

const closest = (target: EventTarget | null, selector: string): HTMLElement | null =>
  (target as Element | null)?.closest?.<HTMLElement>(selector) ?? null;

/** The node drawn for the element with id inside root, or null when root does not show it. */
export function drawnElement(root: ParentNode, id: string): HTMLElement | null {
  return root.querySelector<HTMLElement>(`.cx-element[data-element-id="${CSS.escape(id)}"]`);
}

/** The id of the element a node was drawn for, or undefined when the node is not the node of an element. */
export function drawnElementId(node: Element | null | undefined): string | undefined {
  return node?.classList.contains("cx-element") ? (node as HTMLElement).dataset.elementId : undefined;
}

/**
 * The ids of the elements that hold target, from the one on the slide to the innermost child of its groups. A master
 * graphic gives none.
 */
export function drawnElementPath(slide: Element, target: EventTarget | null): string[] {
  const path: string[] = [];
  let outer: HTMLElement | undefined;
  for (let node = closest(target, ".cx-element"); node && slide.contains(node); node = closest(node.parentElement, ".cx-element")) {
    path.unshift(node.dataset.elementId!);
    outer = node;
  }
  return outer?.dataset.masterGraphic ? [] : path;
}

/** The node drawn for a cell of the table drawn as table. */
export function drawnCell(table: Element, cellId: string): HTMLElement | null {
  return table.querySelector<HTMLElement>(`:scope > .cx-cell[data-cell-id="${CSS.escape(cellId)}"]`);
}

/** The table cell that holds target. */
export function drawnCellAt(target: EventTarget | null): { readonly tableId: string; readonly cellId: string } | undefined {
  const cell = closest(target, ".cx-cell");
  const tableId = drawnElementId(cell?.parentElement);
  return cell && tableId !== undefined ? { tableId, cellId: cell.dataset.cellId! } : undefined;
}

/** The name of the text slot that holds target. */
export function drawnTextSlotAt(target: EventTarget | null): string | undefined {
  return closest(target, "[data-text-slot]")?.dataset.textSlot;
}

/** The text box drawn for a text of the element drawn as element. The position functions of the renderer read it. */
export function drawnText(element: Element, place: DrawnTextPlace = {}): HTMLElement | null {
  if (place.textSlot) return element.querySelector<HTMLElement>(`:scope > [data-text-slot="${CSS.escape(place.textSlot)}"]`);
  const owner = place.cellId ? drawnCell(element, place.cellId) : element;
  return owner?.querySelector<HTMLElement>(":scope > .cx-text") ?? null;
}

/** The text boxes in the node drawn for an element: its own, and those of its cells, text slots and children. */
export function drawnTexts(element: Element): readonly HTMLElement[] {
  return [...element.querySelectorAll<HTMLElement>(".cx-text")];
}

const INTERACTIVE_CUSTOM = '[data-custom-interactive="true"]';

/** Whether target is inside a custom element that takes input itself, so that its events are not the editor's. */
export function inInteractiveCustom(target: EventTarget | null): boolean {
  return closest(target, INTERACTIVE_CUSTOM) !== null;
}

/** The focusable root of the custom element in root that takes input. */
export function interactiveCustomFocusTarget(root: ParentNode): HTMLElement | null {
  return root.querySelector<HTMLElement>(`${INTERACTIVE_CUSTOM} > [tabindex]`);
}

/**
 * Prepares a drawn text box for text input. Hanging punctuation, its spacers, bullets and tabs take no input, so the
 * caret and composed text never go into them. Hanging punctuation gets its usual advance back, and its spacer is hidden,
 * so that selecting it shows the glyph under the native selection. Drawing the text again undoes this.
 */
export function prepareTextForEditing(text: HTMLElement): void {
  for (const el of text.querySelectorAll<HTMLElement>("[data-hang-mark], [data-hang], .cx-bullet, [data-tab]"))
    el.contentEditable = "false";
  for (const mark of text.querySelectorAll<HTMLElement>("[data-hang-mark]")) {
    mark.style.letterSpacing = "";
    const spacer = mark.nextElementSibling as HTMLElement | null;
    if (spacer?.hasAttribute("data-hang")) spacer.style.display = "none";
  }
}

/** Marks a text box being edited while an input method composes text in it. Drawing it again keeps the mark. */
export function markComposing(text: HTMLElement, composing: boolean): void {
  if (composing) text.dataset.composing = "true";
  else delete text.dataset.composing;
}
