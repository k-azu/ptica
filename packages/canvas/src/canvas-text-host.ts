// The element that shows the text being edited in the drawn slide, and its measured extent.

/** Where the edited text is: an element, a cell of a table, or a named text slot of an element. */
export interface TextHostTarget {
  readonly elementId: string;
  readonly cellId?: string | undefined;
  readonly textSlot?: string | undefined;
}

/** A box in slide EMU. */
export interface EmuBox {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

/**
 * Finds the element that shows the text being edited, or undefined when the drawn slide does not show it. kept is the
 * host found last time: the renderer keeps it while the person types, so it is checked before the slide is searched.
 */
export function findTextHost(content: HTMLElement, target: TextHostTarget, kept: HTMLElement | undefined): HTMLElement | undefined {
  const id = target.elementId;
  const parent = kept?.parentElement;
  const element =
    parent?.dataset.elementId === id && content.contains(parent)
      ? parent
      : content.querySelector<HTMLElement>(`[data-element-id="${CSS.escape(id)}"]`);
  const cell = target.cellId
    ? [...(element?.querySelectorAll<HTMLElement>(".cx-cell") ?? [])].find((node) => node.dataset.cellId === target.cellId)
    : undefined;
  const text = target.textSlot
    ? element?.querySelector<HTMLElement>(`:scope > [data-text-slot="${CSS.escape(target.textSlot)}"]`)
    : (target.cellId ? cell : element)?.querySelector<HTMLElement>(":scope > .cx-text");
  return text ?? undefined;
}

/**
 * Measures the text in a host, in slide EMU, from the drawn slide. emuPerPx converts screen px. Returns undefined when
 * the host is not on the slide or shows nothing. Call it after the host is laid out, so that it adds no layout.
 */
export function measureTextHost(doc: Document, slide: HTMLElement, host: HTMLElement | undefined, emuPerPx: number): EmuBox | undefined {
  if (!host || !slide.contains(host)) return undefined;
  const range = doc.createRange();
  range.selectNodeContents(host);
  const rect = range.getBoundingClientRect();
  if (!rect.width && !rect.height) return undefined;
  const origin = slide.getBoundingClientRect();
  return {
    x: (rect.left - origin.left) * emuPerPx,
    y: (rect.top - origin.top) * emuPerPx,
    cx: rect.width * emuPerPx,
    cy: rect.height * emuPerPx,
  };
}

export const sameBox = (a: EmuBox | undefined, b: EmuBox | undefined): boolean =>
  a?.x === b?.x && a?.y === b?.y && a?.cx === b?.cx && a?.cy === b?.cy;
