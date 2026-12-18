import { slideDropOrder } from "@ptica/core/engine";
/** DOMは並べ替えず挿入線だけを出し、ドロップ時に一度だけ文書の操作へ渡す。 */
export class SlideReorder {
  #id: string | undefined;
  #ids: string[] = [];
  #slot: number | undefined;
  #y: number | undefined;
  #frame: number | undefined;
  #section = false;
  readonly #sections: { select(id: string): void; move(id: string, index: number): void } | undefined;
  readonly #list: HTMLElement;
  readonly #enabled: () => boolean;
  readonly #move: (ids: string[], slot: number) => void;
  readonly #select: (id: string) => string[];
  constructor(
    list: HTMLElement,
    enabled: () => boolean,
    move: (ids: string[], slot: number) => void,
    select = (id: string) => [id],
    sections?: { select(id: string): void; move(id: string, index: number): void },
  ) {
    this.#list = list;
    this.#enabled = enabled;
    this.#move = move;
    this.#select = select;
    this.#sections = sections;
    list.addEventListener("dragstart", this.#start);
    list.addEventListener("dragover", this.#over);
    list.addEventListener("dragleave", this.#leave);
    list.addEventListener("drop", this.#drop);
    list.ownerDocument.addEventListener("dragend", this.cancel);
    list.ownerDocument.addEventListener("keydown", this.#key, true);
    list.ownerDocument.defaultView?.addEventListener("blur", this.cancel);
  }
  #buttons() {
    return [
      ...this.#list.querySelectorAll<HTMLElement>(this.#section ? ".pg-section-header[data-section-id]" : ".pg-thumb[data-slide-id]"),
    ];
  }
  /** Whether a slide or section is being dragged. */
  get dragging(): boolean {
    return this.#id !== undefined;
  }
  #all() {
    return [...this.#list.querySelectorAll<HTMLElement>(".pg-thumb, .pg-section-header")];
  }
  #start = (event: DragEvent) => {
    const button = (event.target as Element).closest<HTMLElement>(".pg-thumb[data-slide-id], .pg-section-header[data-section-id]");
    if (!button || !this.#enabled() || !event.dataTransfer) {
      event.preventDefault();
      return;
    }
    this.#section = button.classList.contains("pg-section-header");
    if (this.#section && !this.#sections) {
      event.preventDefault();
      return;
    }
    this.#id = this.#section ? button.dataset.sectionId : button.dataset.slideId;
    event.dataTransfer.effectAllowed = "move";
    event.dataTransfer.setData(this.#section ? "application/x-ptica-section" : "application/x-ptica-slide", this.#id!);
    if (this.#section) {
      this.#sections!.select(this.#id!);
      this.#ids = [this.#id!];
    } else this.#ids = this.#select(this.#id!);
    for (const item of this.#all())
      if (this.#section ? item.dataset.sectionId === this.#id : this.#ids.includes(item.dataset.slideId!)) item.dataset.dragging = "true";
  };
  #mark(): void {
    const buttons = this.#buttons();
    for (const button of this.#all()) delete button.dataset.drop;
    const visible = buttons.filter((button) => !button.hidden);
    const index = visible.findIndex((button) => {
      const r = button.getBoundingClientRect();
      return this.#y! < r.top + r.height / 2;
    });
    this.#slot = index < 0 ? buttons.length : buttons.indexOf(visible[index]!);
    const target =
      buttons[this.#slot] ??
      (this.#section
        ? this.#all()
            .filter((b) => !b.hidden)
            .at(-1)
        : visible.at(-1));
    if (target) target.dataset.drop = this.#slot === buttons.length ? "after" : "before";
  }
  #over = (event: DragEvent) => {
    if (!this.#id || !this.#enabled()) return;
    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
    this.#y = event.clientY;
    this.#mark();
    if (this.#frame === undefined) this.#scroll();
  };
  #scroll = () => {
    this.#frame = undefined;
    if (this.#y === undefined) return;
    const bounds = this.#list.getBoundingClientRect();
    const dy = this.#y < bounds.top + 36 ? -12 : this.#y > bounds.bottom - 36 ? 12 : 0;
    if (!dy) return;
    const before = this.#list.scrollTop;
    this.#list.scrollTop += dy;
    if (this.#list.scrollTop === before) return;
    this.#mark();
    this.#frame = this.#list.ownerDocument.defaultView!.requestAnimationFrame(this.#scroll);
  };
  #leave = (event: DragEvent) => {
    if (event.relatedTarget && this.#list.contains(event.relatedTarget as Node)) return;
    this.#y = undefined;
    this.#slot = undefined;
    for (const button of this.#all()) delete button.dataset.drop;
  };
  #drop = (event: DragEvent) => {
    if (!this.#id || this.#slot === undefined || !this.#enabled()) {
      this.cancel();
      return;
    }
    event.preventDefault();
    const order = this.#buttons().map((b) => (this.#section ? b.dataset.sectionId! : b.dataset.slideId!));
    const slot = this.#slot,
      ids = this.#ids;
    const target = slideDropOrder(order, ids, slot);
    const section = this.#section;
    this.cancel();
    if (target.some((id, i) => id !== order[i])) {
      if (section) this.#sections!.move(ids[0]!, target.indexOf(ids[0]!));
      else this.#move(ids, slot);
    }
  };
  #key = (event: KeyboardEvent) => {
    if (event.key === "Escape" && this.#id) {
      this.cancel();
      event.preventDefault();
      event.stopPropagation();
    }
  };
  cancel = (): void => {
    this.#id = undefined;
    this.#section = false;
    this.#ids = [];
    this.#slot = undefined;
    this.#y = undefined;
    if (this.#frame !== undefined) this.#list.ownerDocument.defaultView!.cancelAnimationFrame(this.#frame);
    this.#frame = undefined;
    for (const button of this.#all()) {
      delete button.dataset.drop;
      delete button.dataset.dragging;
    }
  };
  dispose(): void {
    this.cancel();
    this.#list.removeEventListener("dragstart", this.#start);
    this.#list.removeEventListener("dragover", this.#over);
    this.#list.removeEventListener("dragleave", this.#leave);
    this.#list.removeEventListener("drop", this.#drop);
    this.#list.ownerDocument.removeEventListener("dragend", this.cancel);
    this.#list.ownerDocument.removeEventListener("keydown", this.#key, true);
    this.#list.ownerDocument.defaultView?.removeEventListener("blur", this.cancel);
  }
}
