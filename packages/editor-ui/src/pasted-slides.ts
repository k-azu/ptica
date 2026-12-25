import type { SlideCanvas } from "@ptica/canvas";
import type { SlideFit, SlideLook } from "@ptica/core/app-api";
import { EDGE_GAP } from "./bubble-place.ts";
import { iconButton, iconSegments } from "./icon-controls.ts";

const LOOKS = { source: "元の見た目のまま", document: "この文書に合わせる" };
const FITS = { contain: "全体を収める", cover: "端まで広げる" };

interface PastedSlidesHost {
  readonly canvas: SlideCanvas;
  readonly workspace: HTMLElement;
  /** Whether the document can be changed now, which the person hears of when it cannot. */
  takesEdits(): boolean;
  /** Another view takes the place of the slide. */
  covered(): boolean;
  /** The height of the tools at the foot, which lie over the workspace. */
  dockHeight(): number;
  /** The box of a slide in the list, while it shows there. */
  thumbnail(slideId: string): DOMRect | undefined;
  /** Gives the focus back to the slides. */
  leave(): void;
}

/**
 * Asks how slides of another document should look here, beside those that were just pasted. It goes with the next change
 * of the document.
 */
export class PastedSlidesBar {
  /** The region stays, so that a screen reader reads what comes into it. */
  readonly #region: HTMLElement;
  readonly #h: PastedSlidesHost;
  #bar: HTMLElement | undefined;
  /** The first of the slides that the bar is about, and that the person closed it for. */
  #slide: string | undefined;
  #closed: string | undefined;

  constructor(host: PastedSlidesHost) {
    this.#h = host;
    const doc = host.workspace.ownerDocument;
    this.#region = doc.createElement("div");
    this.#region.className = "pg-pasted";
    this.#region.setAttribute("role", "status");
    this.#region.addEventListener("keydown", (event) => {
      if (event.key !== "Escape" || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      this.#close();
    });
    host.workspace.append(this.#region);
  }

  update(): void {
    const pasted = this.#h.covered() ? null : this.#h.canvas.clipboard.pastedSlides;
    const slide = pasted?.slideIds[0];
    if (slide === this.#closed && slide !== undefined) return;
    if (slide !== this.#slide) {
      this.#slide = slide;
      const focused = this.#region.contains(this.#region.ownerDocument.activeElement);
      this.#build();
      if (focused) this.#h.leave();
    }
    this.place();
  }
  /** Beside the last of the slides in the list, or at the foot while the list does not show it. */
  place(): void {
    const pasted = this.#bar && this.#h.canvas.clipboard.pastedSlides;
    if (!pasted) return;
    const thumbnail = this.#h.thumbnail(pasted.slideIds.at(-1)!);
    this.#region.toggleAttribute("data-beside", !!thumbnail);
    if (!thumbnail) {
      this.#region.style.top = "";
      return;
    }
    const { top, height } = this.#h.workspace.getBoundingClientRect();
    const last = height - this.#h.dockHeight() - this.#region.offsetHeight - EDGE_GAP;
    this.#region.style.top = `${Math.round(Math.max(EDGE_GAP, Math.min(thumbnail.top - top, last)))}px`;
  }
  /** Gives the focus to the choice. Returns false when there is none. */
  focus(): boolean {
    const chosen = this.#bar?.querySelector<HTMLElement>('[aria-checked="true"]');
    chosen?.focus();
    return !!chosen;
  }
  #close(): void {
    this.#closed = this.#slide;
    this.#slide = undefined;
    this.#build();
    this.#h.leave();
  }

  #build(): void {
    this.#bar = undefined;
    this.#region.replaceChildren();
    const { clipboard } = this.#h.canvas;
    const pasted = this.#slide === undefined ? null : clipboard.pastedSlides;
    if (!pasted) return;
    const doc = this.#region.ownerDocument;
    const bar = doc.createElement("div");
    bar.className = "pg-pasted-bar";
    bar.setAttribute("role", "group");
    bar.setAttribute("aria-label", "貼り付け方");
    const { look, fit } = pasted;
    if (look) bar.append(this.#choice("見た目", LOOKS, look, (look) => ({ look })));
    if (fit) bar.append(this.#choice("大きさ", FITS, fit, (fit) => ({ fit })));
    bar.append(iconButton(doc, "閉じる", "close", () => this.#close()));
    this.#region.append(bar);
    this.#bar = bar;
  }
  #choice<T extends SlideLook | SlideFit>(
    name: string,
    names: Readonly<Record<T, string>>,
    value: T,
    choice: (value: T) => { look?: SlideLook; fit?: SlideFit },
  ): HTMLElement {
    const doc = this.#region.ownerDocument;
    const select = doc.createElement("select");
    select.setAttribute("aria-label", name);
    for (const key of Object.keys(names) as T[]) {
      const option = doc.createElement("option");
      option.value = key;
      option.textContent = names[key];
      option.selected = key === value;
      select.append(option);
    }
    select.addEventListener("change", () => {
      const next = select.value as T;
      if (this.#h.takesEdits()) this.#h.canvas.clipboard.changePastedSlides(choice(next));
      const { look, fit } = this.#h.canvas.clipboard.pastedSlides ?? {};
      if (!this.#bar?.contains(select) || next === look || next === fit) return;
      // The slides stayed as they were, and the bar says so.
      this.#build();
      this.focus();
    });
    return iconSegments(select, names);
  }
}
