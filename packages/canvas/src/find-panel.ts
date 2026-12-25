import type { FindOptions } from "@ptica/core/engine";
import { type CanvasKeyName, canvasKeys, findKeys, passesOn } from "./key-table.ts";

/** The browser runs these in the fields. VS Code would run them for the document. */
const FIELD_KEYS = new Set<CanvasKeyName>(["undo", "redo", "cut", "copy", "paste", "pasteFormat", "selectAll"]);

interface FindPanelHost {
  search(query: string, options: FindOptions): void;
  move(direction: 1 | -1): void;
  replace(text: string): void;
  replaceAll(text: string): void;
  close(): void;
}

const ICONS = { toggle: "m6 9 6 6 6-6", previous: "M12 20V4M5 11l7-7 7 7", next: "M12 4v16M5 13l7 7 7-7", close: "M6 6l12 12M18 6 6 18" };

function icon(doc: Document, name: keyof typeof ICONS): SVGSVGElement {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  for (const [key, value] of Object.entries({
    viewBox: "0 0 24 24",
    width: "14",
    height: "14",
    fill: "none",
    stroke: "currentColor",
    "stroke-width": "1.7",
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "aria-hidden": "true",
  }))
    svg.setAttribute(key, value);
  const path = doc.createElementNS(svg.namespaceURI, "path");
  path.setAttribute("d", ICONS[name]);
  svg.append(path);
  return svg;
}

/** The small window to find and replace in the whole document. It lies at the upper right, over the slide, as in VS Code. */
export class FindPanel {
  readonly element: HTMLElement;
  readonly #query: HTMLInputElement;
  readonly #replacement: HTMLInputElement;
  readonly #matchCase: HTMLInputElement;
  readonly #wholeWord: HTMLInputElement;
  readonly #count: HTMLElement;
  readonly #toggle: HTMLButtonElement;
  readonly #replaceRow: HTMLElement;
  /** The buttons that need a match. */
  readonly #onMatches: readonly HTMLButtonElement[];
  readonly #host: FindPanelHost;
  readonly #translate: (text: string) => string;

  constructor(doc: Document, host: FindPanelHost, translate: (text: string) => string = (text) => text) {
    this.#host = host;
    this.#translate = translate;
    const element = doc.createElement("section");
    element.className = "pg-find";
    element.setAttribute("aria-label", translate("検索と置換"));
    element.hidden = true;
    this.element = element;
    const box = (parent: HTMLElement, className: string): HTMLElement => {
      const node = doc.createElement("div");
      node.className = className;
      parent.append(node);
      return node;
    };
    const input = (parent: HTMLElement, label: string) => {
      const node = doc.createElement("input");
      node.type = "text";
      node.placeholder = translate(label);
      node.setAttribute("aria-label", translate(label));
      parent.append(node);
      return node;
    };
    const button = (parent: HTMLElement, label: string, content: string | SVGSVGElement, run: () => void, keys?: string) => {
      const node = doc.createElement("button");
      node.type = "button";
      node.append(typeof content === "string" ? translate(content) : content);
      node.title = keys ? `${translate(label)}　${keys}` : translate(label);
      node.setAttribute("aria-label", translate(label));
      node.onclick = run;
      parent.append(node);
      return node;
    };
    const check = (parent: HTMLElement, label: string) => {
      const wrap = doc.createElement("label");
      const node = doc.createElement("input");
      node.type = "checkbox";
      node.addEventListener("change", () => this.#search());
      wrap.append(node, translate(label));
      parent.append(wrap);
      return node;
    };
    const { platform } = doc.defaultView!.navigator;
    const search = box(element, "pg-find-row");
    this.#toggle = button(search, "置換を開く", icon(doc, "toggle"), () => this.#showReplace(!!this.#replaceRow.hidden));
    this.#toggle.classList.add("pg-find-toggle");
    const field = box(search, "pg-find-field");
    this.#query = input(field, "検索する文字");
    this.#query.addEventListener("input", () => this.#search());
    this.#count = doc.createElement("span");
    this.#count.className = "pg-find-count";
    this.#count.setAttribute("role", "status");
    field.append(this.#count);
    const moves = box(search, "pg-find-moves");
    const previous = button(moves, "前を検索", icon(doc, "previous"), () => host.move(-1), findKeys.label("previous", platform));
    const next = button(moves, "次を検索", icon(doc, "next"), () => host.move(1), findKeys.label("next", platform));
    button(moves, "検索を閉じる", icon(doc, "close"), () => host.close(), findKeys.label("close", platform));
    this.#replaceRow = box(element, "pg-find-row pg-find-below");
    this.#replacement = input(this.#replaceRow, "置き換える文字");
    this.#onMatches = [
      previous,
      next,
      button(this.#replaceRow, "置換", "置換", () => host.replace(this.#replacement.value)),
      button(this.#replaceRow, "すべて置換", "すべて", () => host.replaceAll(this.#replacement.value)),
    ];
    const options = box(element, "pg-find-row pg-find-below");
    this.#matchCase = check(options, "大文字と小文字");
    this.#wholeWord = check(options, "単語ごと");
    this.#showReplace(false);
    element.addEventListener("keydown", (event) => {
      if (event.isComposing) return;
      const pressed = findKeys.find(event);
      const shortcut = canvasKeys.find(event);
      if (pressed === "close") host.close();
      else if (pressed && event.target === this.#query) host.move(pressed === "previous" ? -1 : 1);
      else if (pressed && event.target === this.#replacement) host.replace(this.#replacement.value);
      else if (shortcut === "find" || shortcut === "replace") this.open(shortcut === "replace");
      else {
        // The canvas leaves the keys that go on from here alone, so that VS Code has them, such as Ctrl+S and Ctrl+B.
        if (!passesOn(event) || (shortcut && FIELD_KEYS.has(shortcut))) event.stopPropagation();
        return;
      }
      event.preventDefault();
      event.stopPropagation();
    });
  }

  #search(): void {
    this.#host.search(this.#query.value, { matchCase: this.#matchCase.checked, wholeWord: this.#wholeWord.checked });
  }

  #showReplace(shown: boolean): void {
    this.#replaceRow.hidden = !shown;
    const label = this.#translate(shown ? "置換を閉じる" : "置換を開く");
    this.#toggle.setAttribute("aria-expanded", String(shown));
    this.#toggle.setAttribute("aria-label", label);
    this.#toggle.title = label;
  }

  get isOpen(): boolean {
    return !this.element.hidden;
  }

  /**
   * Opens the window, with the row to replace when asked for, or else as it is. The keyboard goes to what is left to type:
   * to the replacement when the words to search for are there already.
   */
  open(replace: boolean, query?: string): void {
    const again = this.isOpen;
    const known = !!query || (this.element.contains(this.element.ownerDocument.activeElement) && !!this.#query.value);
    this.element.hidden = false;
    if (replace || !again) this.#showReplace(replace);
    if (query) this.#query.value = query;
    const field = replace && known ? this.#replacement : this.#query;
    field.focus();
    field.select();
    if (query || !again) this.#search();
  }

  close(): void {
    this.element.hidden = true;
  }

  /** Shows which match is the current one: its index, or -1 for none. */
  show(index: number, count: number, query: string): void {
    this.#count.textContent = !query ? "" : count ? `${index < 0 ? "-" : index + 1} / ${count}` : this.#translate("見つかりません");
    this.element.toggleAttribute("data-missed", !!query && !count);
    const focused = this.element.ownerDocument.activeElement;
    for (const button of this.#onMatches) button.disabled = !count;
    // The last match was replaced, and a button that is off loses the keyboard.
    if (!count && this.#onMatches.includes(focused as HTMLButtonElement)) this.#query.focus();
  }
}
