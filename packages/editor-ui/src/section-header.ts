// The heading of a section in the slide list.
import { setText } from "./editor-shell.ts";
import { propertyIcon, tooltip } from "./icon-controls.ts";
import { NameField } from "./name-field.ts";

/** What the heading shows of its section. */
interface SectionView {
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
  #field: NameField | undefined;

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
    this.element.draggable = editable && !this.#field;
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
    (this.#field?.element ?? this.#title).focus({ preventScroll: true });
  }

  /**
   * Lets the person type another name. With the merge key of the change before, both are one step of the history.
   */
  rename(mergeKey?: string): void {
    if (this.#field || !this.#view?.editable) return;
    this.#field = new NameField(this.#doc, {
      label: "セクション名",
      value: this.#view.name,
      take: (name) => this.#actions.rename(name, mergeKey),
      closed: (keyboard) => {
        this.#field = undefined;
        this.#title.hidden = false;
        if (this.#view) this.update(this.#view);
        if (keyboard) this.focus();
      },
    });
    this.#title.hidden = true;
    this.element.draggable = false;
    this.element.append(this.#field.element);
    this.#field.start();
  }

  /** Gives up a name that is being typed, as when another document opens. */
  cancelRename(): void {
    this.#field?.close();
  }
}
