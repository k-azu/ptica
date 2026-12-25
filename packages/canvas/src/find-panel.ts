import type { FindOptions } from "@ptica/core/engine";
import { canvasKeys, findKeys } from "./key-table.ts";

interface FindPanelHost {
  search(query: string, options: FindOptions): void;
  move(direction: 1 | -1): void;
  replace(text: string): void;
  replaceAll(text: string): void;
  close(): void;
}

/** 文書全体の検索と置換の小さな窓。編集画面を隠さないよう、スライドの上の右端に置く。 */
export class FindPanel {
  readonly element: HTMLElement;
  readonly #query: HTMLInputElement;
  readonly #replacement: HTMLInputElement;
  readonly #matchCase: HTMLInputElement;
  readonly #wholeWord: HTMLInputElement;
  readonly #count: HTMLElement;
  readonly #replaceRow: HTMLElement;
  readonly #host: FindPanelHost;

  constructor(doc: Document, host: FindPanelHost, translate: (text: string) => string = (text) => text) {
    this.#host = host;
    const element = doc.createElement("section");
    element.className = "pg-find";
    element.setAttribute("aria-label", translate("検索と置換"));
    element.hidden = true;
    this.element = element;
    const row = () => {
      const node = doc.createElement("div");
      node.className = "pg-find-row";
      element.append(node);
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
    const button = (parent: HTMLElement, label: string, text: string, run: () => void, keys?: string) => {
      const node = doc.createElement("button");
      node.type = "button";
      node.textContent = translate(text);
      node.title = keys ? `${translate(label)}　${keys}` : translate(label);
      node.setAttribute("aria-label", translate(label));
      node.onclick = run;
      parent.append(node);
    };
    const check = (parent: HTMLElement, label: string) => {
      const wrap = doc.createElement("label");
      const node = doc.createElement("input");
      node.type = "checkbox";
      node.addEventListener("change", () => this.#search());
      wrap.append(node, label);
      parent.append(wrap);
      return node;
    };
    const search = row();
    this.#query = input(search, "検索する文字");
    this.#query.addEventListener("input", () => this.#search());
    this.#count = doc.createElement("span");
    this.#count.className = "pg-find-count";
    this.#count.setAttribute("role", "status");
    search.append(this.#count);
    const { platform } = doc.defaultView!.navigator;
    button(search, "前を検索", "↑", () => host.move(-1), findKeys.label("previous", platform));
    button(search, "次を検索", "↓", () => host.move(1), findKeys.label("next", platform));
    button(search, "検索を閉じる", "×", () => host.close(), findKeys.label("close", platform));
    const options = row();
    this.#matchCase = check(options, "大文字と小文字を区別");
    this.#wholeWord = check(options, "単語単位");
    this.#replaceRow = row();
    this.#replacement = input(this.#replaceRow, "置換後の文字");
    button(this.#replaceRow, "置換", "置換", () => host.replace(this.#replacement.value));
    button(this.#replaceRow, "すべて置換", "すべて置換", () => host.replaceAll(this.#replacement.value));
    element.addEventListener("keydown", (event) => {
      if (event.isComposing) return;
      const pressed = findKeys.find(event);
      if (pressed === "close") host.close();
      else if (pressed && event.target === this.#query) host.move(pressed === "previous" ? -1 : 1);
      else if (pressed && event.target === this.#replacement) host.replace(this.#replacement.value);
      else {
        // Typing here must not run the canvas shortcuts. Ctrl with another key goes on to the application, such as Ctrl+S.
        if (canvasKeys.find(event) || !(event.ctrlKey || event.metaKey)) event.stopPropagation();
        return;
      }
      event.preventDefault();
      event.stopPropagation();
    });
  }

  #search(): void {
    this.#host.search(this.#query.value, { matchCase: this.#matchCase.checked, wholeWord: this.#wholeWord.checked });
  }

  get isOpen(): boolean {
    return !this.element.hidden;
  }

  open(replace: boolean, query?: string): void {
    this.element.hidden = false;
    this.#replaceRow.hidden = !replace;
    if (query) this.#query.value = query;
    this.#query.focus();
    this.#query.select();
    this.#search();
  }

  close(): void {
    this.element.hidden = true;
  }

  /** index は0始まり。未選択は-1。 */
  show(index: number, count: number, query: string): void {
    this.#count.textContent = !query ? "" : count ? `${index < 0 ? "-" : index + 1} / ${count}` : "見つかりません";
  }

  refresh(): void {
    this.#search();
  }
}
