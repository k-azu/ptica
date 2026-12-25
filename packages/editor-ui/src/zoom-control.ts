// The zoom of a slide on screen: its levels, its keys and the control at the right end of the footer. The editor and the
// one-slide view of a comparison show the same control in the same place.

import { type CanvasFit, type KeyPress, KeyTable } from "@ptica/canvas";
import { setText } from "./editor-shell.ts";
import { iconButton } from "./icon-controls.ts";

export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 4;
const SELECTION = "selection";
/** The zoom levels that the control and the keys step through. */
const ZOOM_STEPS: readonly number[] = [0.25, 0.5, 0.75, 1, 1.5, 2, 3, 4];

export function clampZoom(zoom: number): number {
  return Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, zoom));
}

/** The next zoom level above or below `zoom`, or `zoom` itself past the last level. */
export function stepZoom(zoom: number, direction: 1 | -1): number {
  const next = direction > 0 ? ZOOM_STEPS.find((step) => step > zoom * 1.001) : ZOOM_STEPS.findLast((step) => step < zoom / 1.001);
  return next ?? zoom;
}

/** A key alone, and with Ctrl for while something is selected, where a key alone is text. */
const withMod = (key: string, alias?: true) =>
  [
    { key, shift: "any", ...(alias && { alias }) },
    { key, shift: "any", mod: true, alias: true },
  ] as const satisfies KeyPress[];

export const zoomKeys = new KeyTable({
  in: [...withMod("+"), ...withMod("=", true)],
  out: withMod("-"),
  fit: withMod("0"),
  actual: withMod("1"),
  selection: withMod("2"),
});

/** The zoom that a key asks for, or undefined for any other key. */
export function zoomForKey(event: KeyboardEvent, zoom: number): number | CanvasFit | typeof SELECTION | undefined {
  if (event.isComposing || event.keyCode === 229) return undefined;
  switch (zoomKeys.find(event)) {
    case "in":
      return stepZoom(zoom, 1);
    case "out":
      return stepZoom(zoom, -1);
    case "fit":
      return "fit";
    case "actual":
      return 1;
    case "selection":
      return SELECTION;
  }
  return undefined;
}

/** The words of the list, and those that a small editor has room for. */
const FITS: readonly [CanvasFit, string, string][] = [
  ["fit", "画面に合わせる", "合わせる"],
  ["fit-width", "幅に合わせる", "幅"],
];

/**
 * − 画面に合わせる +. What it asks for goes to `set`, and `show` tells it the zoom on screen. With `selection` it also
 * offers to zoom to what is selected.
 */
export class ZoomControl {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #out: HTMLButtonElement;
  readonly #in: HTMLButtonElement;
  readonly #select: HTMLSelectElement;
  readonly #short: HTMLElement;
  #zoom = 1;
  #fit: CanvasFit | null = "fit";

  constructor(
    doc: Document,
    set: (zoom: number | CanvasFit) => void,
    selection?: { readonly selected: () => boolean; readonly zoomTo: () => void },
  ) {
    this.#doc = doc;
    this.element = doc.createElement("div");
    this.element.className = "pg-zoom";
    this.element.setAttribute("role", "group");
    this.element.setAttribute("aria-label", "ズーム");
    this.#out = iconButton(doc, "縮小", [doc.createTextNode("−")], () => set(stepZoom(this.#zoom, -1)), zoomKeys.presses("out")[0]);
    this.#in = iconButton(doc, "拡大", [doc.createTextNode("+")], () => set(stepZoom(this.#zoom, 1)), zoomKeys.presses("in")[0]);
    this.#select = doc.createElement("select");
    this.#select.setAttribute("aria-label", "表示倍率");
    const { platform } = doc.defaultView!.navigator;
    this.#select.title = `表示倍率（${zoomKeys.label("fit", platform)}: 画面に合わせる、${zoomKeys.label("actual", platform)}: 100%）`;
    const toSelection = this.#option(SELECTION, "選んだものに合わせる");
    this.#select.append(
      ...FITS.map(([value, text]) => this.#option(value, text)),
      ...(selection ? [toSelection] : []),
      ...ZOOM_STEPS.map((step) => this.#option(String(step), `${step * 100}%`)),
    );
    // Asked when the person comes to the control, so that a change of the selection does not touch the footer.
    this.#select.onfocus = () => {
      toSelection.disabled = !selection?.selected();
    };
    this.#select.onchange = () => {
      const { value } = this.#select;
      if (value === SELECTION) selection?.zoomTo();
      else set(FITS.find(([fit]) => fit === value)?.[0] ?? Number(value));
      // Where the zoom could not change, as while text is being composed, the control goes back to what is on screen.
      this.show(this.#zoom, this.#fit);
    };
    // A small editor shows this in place of the field, which lies over it unseen.
    this.#short = doc.createElement("span");
    this.#short.className = "pg-zoom-short";
    this.#short.setAttribute("aria-hidden", "true");
    const choice = doc.createElement("div");
    choice.className = "pg-zoom-choice";
    choice.append(this.#short, this.#select);
    this.element.append(this.#out, choice, this.#in);
  }

  show(zoom: number, fit: CanvasFit | null): void {
    this.#zoom = zoom;
    this.#fit = fit;
    this.#out.disabled = stepZoom(zoom, -1) === zoom;
    this.#in.disabled = stepZoom(zoom, 1) === zoom;
    const step = ZOOM_STEPS.find((value) => Math.abs(value - zoom) < 1e-6);
    const value = fit ?? String(step ?? zoom);
    const shown = this.#select.querySelector<HTMLOptionElement>("[data-custom]");
    if (shown?.value !== value) {
      shown?.remove();
      if (!fit && step === undefined) {
        const custom = this.#option(value, `${Math.round(zoom * 100)}%`);
        custom.dataset.custom = "";
        this.#select.append(custom);
      }
    }
    if (this.#select.value !== value) this.#select.value = value;
    setText(this.#short, FITS.find(([of]) => of === fit)?.[2] ?? `${Math.round(zoom * 100)}%`);
  }

  #option(value: string, text: string): HTMLOptionElement {
    const option = this.#doc.createElement("option");
    option.value = value;
    option.textContent = text;
    return option;
  }
}
