// The element that shows the text being edited in the drawn slide, and its measured extent.
import { drawnElement, drawnElementId, drawnText, drawnTexts } from "@ptica/renderer/engine";

/** Where the edited text is: an element, a cell of a table, or a named text slot of an element. */
interface TextHostTarget {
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
  const parent = kept?.parentElement;
  const element =
    parent && drawnElementId(parent) === target.elementId && content.contains(parent) ? parent : drawnElement(content, target.elementId);
  return (element && drawnText(element, target)) ?? undefined;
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

/** The box around some boxes on the screen, or undefined without any. */
export function boxAround(boxes: readonly DOMRect[]): DOMRect | undefined {
  if (!boxes.length) return undefined;
  const left = Math.min(...boxes.map((box) => box.left)),
    top = Math.min(...boxes.map((box) => box.top));
  return new DOMRect(left, top, Math.max(...boxes.map((box) => box.right)) - left, Math.max(...boxes.map((box) => box.bottom)) - top);
}

/**
 * The boxes on the screen of the texts that a drawn element shows, which can run out of its frame. The text in host is
 * being edited: the caret can be in it where it shows nothing.
 */
export function shownTextBoxes(element: Element, host: HTMLElement | undefined): DOMRect[] {
  const range = element.ownerDocument.createRange();
  return drawnTexts(element).flatMap((text) => {
    if (text !== host && !/[^\s\u200b]/u.test(text.textContent)) return [];
    range.selectNodeContents(text);
    return range.getBoundingClientRect();
  });
}

export const sameBox = (a: EmuBox | undefined, b: EmuBox | undefined): boolean =>
  a?.x === b?.x && a?.y === b?.y && a?.cx === b?.cx && a?.cy === b?.cy;
