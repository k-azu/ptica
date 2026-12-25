// The heading of a section in the slide list.
import { setText } from "./editor-shell.ts";
import { showFieldProblem } from "./field-problem.ts";
import { propertyIcon, tooltip } from "./icon-controls.ts";

/** What the heading shows of its section. */
export interface SectionView {
  readonly name: string;
  readonly slides: number;
  readonly folded: boolean;
  /** Its folded slides hold the one that shows. */
  readonly current: boolean;
  /** Its folded slides hold one that an agent changed and the person has not seen. */
  readonly unseen: boolean;
  /** It can be renamed and dragged. */
  readonly editable: boolean;
}

interface SectionActions {
  /** Folds or unfolds the section. `pointer` is false for the keyboard. */
  toggle(pointer: boolean): void;
  /** `mergeKey` is that of the change that the name belongs to. Returns false when the section could not take the name. */
  rename(name: string, mergeKey: string | undefined): boolean;
}

/** A press on the heading folds the section, and a double click on the name changes the name in its place. */
export class SectionHeader {
  readonly element: HTMLElement;
  readonly #doc: Document;
  readonly #actions: SectionActions;
  readonly #title: HTMLButtonElement;
  readonly #name: HTMLElement;
  readonly #count: HTMLElement;
  #view: SectionView | undefined;
  #input: HTMLInputElement | undefined;

  constructor(doc: Document, id: string, actions: SectionActions) {
    this.#doc = doc;
    this.#actions = actions;
    this.element = doc.createElement("div");
    this.element.className = "pg-section-header";
    this.element.dataset.sectionId = id;
    this.#title = doc.createElement("button");
    this.#title.type = "button";
    this.#title.className = "pg-section-title";
    this.#name = doc.createElement("span");
    this.#name.className = "pg-section-name";
    this.#count = doc.createElement("span");
    this.#count.className = "pg-section-count";
    this.#title.append(propertyIcon(doc, "chevron"), this.#name, this.#count);
    // The two presses of a double click fold and unfold, so that a single one never has to wait for a second.
    this.#title.addEventListener("click", (event) => actions.toggle(event.detail > 0));
    this.#name.addEventListener("dblclick", () => this.rename());
    this.element.append(this.#title);
  }

  update(view: SectionView): void {
    this.#view = view;
    const { name, slides, folded, current, unseen, editable } = view;
    this.element.draggable = editable && !this.#input;
    this.element.toggleAttribute("data-unseen", unseen);
    setText(this.#name, name);
    setText(this.#count, `${slides}枚`);
    this.#title.setAttribute("aria-expanded", String(!folded));
    this.#title.setAttribute("aria-label", `セクション: ${name} ${slides}枚${unseen ? "（AI が変更）" : ""}`);
    if (current) this.#title.setAttribute("aria-current", "true");
    else this.#title.removeAttribute("aria-current");
    this.#title.title = tooltip(this.#doc, `${name}\nダブルクリックで名前を変更`, { key: "F2" });
  }

  focus(): void {
    (this.#input ?? this.#title).focus({ preventScroll: true });
  }

  /**
   * Lets the person type another name. Enter and leaving the field take it, and Escape does not. With the merge key of
   * the change before, both are one step of the history.
   */
  rename(mergeKey?: string): void {
    if (this.#input || !this.#view?.editable) return;
    const input = this.#doc.createElement("input");
    input.className = "pg-section-input";
    input.setAttribute("aria-label", "セクション名");
    input.maxLength = 120;
    input.value = this.#view.name;
    input.addEventListener("input", () => showFieldProblem(input, undefined));
    input.addEventListener("blur", () => {
      if (this.#input !== input) return;
      if (input.value.trim()) this.#take(input.value, mergeKey);
      this.#close();
    });
    input.addEventListener("keydown", (event) => {
      if (event.isComposing || event.keyCode === 229 || (event.key !== "Enter" && event.key !== "Escape")) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.key === "Enter") {
        if (!input.value.trim()) showFieldProblem(input, "セクション名を入力してください");
        if (!input.value.trim() || !this.#take(input.value, mergeKey)) return;
      }
      this.#close();
      this.focus();
    });
    this.#input = input;
    this.#title.hidden = true;
    this.element.draggable = false;
    this.element.append(input);
    input.focus({ preventScroll: true });
    input.select();
  }

  /** Gives up a name that is being typed, as when another document opens. */
  cancelRename(): void {
    this.#close();
  }

  #take(value: string, mergeKey: string | undefined): boolean {
    const name = value.trim();
    return name === this.#view?.name || this.#actions.rename(name, mergeKey);
  }

  #close(): void {
    const input = this.#input;
    if (!input) return;
    // Taking the field out of the page also blurs it, which must not take the name.
    this.#input = undefined;
    showFieldProblem(input, undefined);
    input.remove();
    this.#title.hidden = false;
    if (this.#view) this.update(this.#view);
  }
}
