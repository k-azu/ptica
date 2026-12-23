// The zoom of a slide on screen: its levels, its keys and the control at the right end of the footer. The editor and the
// one-slide view of a comparison show the same control in the same place.

export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 4;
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

/** The zoom that a key asks for, or undefined for any other key: + and − step, 0 fits the slide, 1 shows it at 100%. */
export function zoomForKey(event: KeyboardEvent, zoom: number): number | "fit" | undefined {
  if (event.isComposing || event.keyCode === 229 || event.ctrlKey || event.metaKey || event.altKey) return undefined;
  switch (event.key) {
    case "+":
    case "=":
      return stepZoom(zoom, 1);
    case "-":
      return stepZoom(zoom, -1);
    case "0":
      return "fit";
    case "1":
      return 1;
  }
  return undefined;
}

/** − 画面に合わせる +. What it asks for goes to `set`, and `show` tells it the zoom on screen. */
export class ZoomControl {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #out: HTMLButtonElement;
  readonly #in: HTMLButtonElement;
  readonly #select: HTMLSelectElement;
  #zoom = 1;
  #fit = true;

  constructor(doc: Document, set: (zoom: number | "fit") => void) {
    this.#doc = doc;
    this.element = doc.createElement("div");
    this.element.className = "pg-zoom";
    this.element.setAttribute("role", "group");
    this.element.setAttribute("aria-label", "ズーム");
    this.#out = this.#button("−", "縮小", "縮小 (−)", () => set(stepZoom(this.#zoom, -1)));
    this.#in = this.#button("+", "拡大", "拡大 (+)", () => set(stepZoom(this.#zoom, 1)));
    this.#select = doc.createElement("select");
    this.#select.setAttribute("aria-label", "表示倍率");
    this.#select.title = "表示倍率（0: 画面に合わせる、1: 100%）";
    this.#select.append(this.#option("fit", "画面に合わせる"), ...ZOOM_STEPS.map((step) => this.#option(String(step), `${step * 100}%`)));
    this.#select.onchange = () => {
      const { value } = this.#select;
      set(value === "fit" ? "fit" : Number(value));
      // Where the zoom could not change, as while text is being composed, the control goes back to what is on screen.
      this.show(this.#zoom, this.#fit);
    };
    this.element.append(this.#out, this.#select, this.#in);
  }

  show(zoom: number, fit: boolean): void {
    this.#zoom = zoom;
    this.#fit = fit;
    this.#out.disabled = stepZoom(zoom, -1) === zoom;
    this.#in.disabled = stepZoom(zoom, 1) === zoom;
    const step = ZOOM_STEPS.find((value) => Math.abs(value - zoom) < 1e-6);
    const value = fit ? "fit" : String(step ?? zoom);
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
  }

  #option(value: string, text: string): HTMLOptionElement {
    const option = this.#doc.createElement("option");
    option.value = value;
    option.textContent = text;
    return option;
  }

  #button(text: string, label: string, title: string, run: () => void): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = text;
    button.title = title;
    button.setAttribute("aria-label", label);
    button.onclick = run;
    return button;
  }
}
