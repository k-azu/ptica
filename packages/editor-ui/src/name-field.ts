// A field in the place of a name in a list, where the person types another one.
import { showFieldProblem } from "./field-problem.ts";

/** What a document takes as a name. */
const LONGEST = 120;

interface NameFieldOptions {
  /** What the name is of, such as セクション名. */
  readonly label: string;
  readonly value: string;
  /** Takes the new name, without spaces around it. Returns false when it could not be taken, and the field stays. */
  take(name: string): boolean;
  /** The field is gone. With the keyboard, the focus goes back to what has the name. */
  closed(keyboard: boolean): void;
}

/** Enter and leaving the field take the name, and Escape does not. */
export class NameField {
  readonly element: HTMLInputElement;
  readonly #options: NameFieldOptions;
  #open = true;

  constructor(doc: Document, options: NameFieldOptions) {
    this.#options = options;
    const input = doc.createElement("input");
    this.element = input;
    input.className = "pg-name-input";
    input.setAttribute("aria-label", options.label);
    input.maxLength = LONGEST;
    input.value = options.value;
    input.addEventListener("input", () => showFieldProblem(input, undefined));
    input.addEventListener("blur", () => {
      if (!this.#open) return;
      if (input.value.trim()) this.#take();
      this.close();
    });
    input.addEventListener("keydown", (event) => {
      if (event.isComposing || event.keyCode === 229 || (event.key !== "Enter" && event.key !== "Escape")) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.key === "Enter") {
        if (!input.value.trim()) showFieldProblem(input, `${options.label}を入力してください`);
        if (!input.value.trim() || !this.#take()) return;
      }
      this.close(true);
    });
  }

  /** Gives the field the keyboard, once it is on the page. */
  start(): void {
    this.element.focus({ preventScroll: true });
    this.element.select();
  }

  /** Gives up a name that is being typed. */
  close(keyboard = false): void {
    if (!this.#open) return;
    // Taking the field out of the page also blurs it, which must not take the name.
    this.#open = false;
    showFieldProblem(this.element, undefined);
    this.element.remove();
    this.#options.closed(keyboard);
  }

  #take(): boolean {
    const name = this.element.value.trim();
    return name === this.#options.value || this.#options.take(name);
  }
}
