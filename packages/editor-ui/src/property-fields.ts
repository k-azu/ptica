import type { FontChoiceOptions } from "@ptica/canvas";
import { fontPicker } from "./font-picker.ts";
import { linePicker } from "./line-picker.ts";
import { decoratePropertyInput, propertyNumber } from "./property-controls.ts";

/**
 * 普段は使わない設定をまとめる折りたたみ。閉じていても入力欄はDOMに残し、変更は元の節の処理で受ける。
 * data-details に要約の文言を持たせ、編集画面が開閉の状態を覚えるときの鍵にする。
 */
export function detailsBlock(parent: HTMLElement, summary: string): HTMLElement {
  const doc = parent.ownerDocument;
  const details = doc.createElement("details");
  details.className = "pg-details";
  details.dataset.details = summary;
  const head = doc.createElement("summary");
  head.textContent = summary;
  const body = doc.createElement("div");
  body.className = "pg-details-body";
  details.append(head, body);
  parent.append(details);
  return body;
}

/** プロパティの値と変更済み項目を保持し、部分変更だけを文書へ渡す。 */
export class PropertyFields {
  readonly dirty = new Set<string>();
  readonly fields = new Map<string, HTMLInputElement | HTMLSelectElement>();
  readonly parent: HTMLElement;
  /** 欄を追加する先。details() の後はその中に追加する。 */
  #target: HTMLElement;
  private readonly fonts: FontChoiceOptions;
  constructor(parent: HTMLElement, title?: string, fonts: FontChoiceOptions = {}) {
    this.fonts = fonts;
    this.parent = parent.ownerDocument.createElement("section");
    this.parent.className = "pg-fields";
    if (title) {
      const heading = parent.ownerDocument.createElement("h3");
      heading.textContent = title;
      this.parent.append(heading);
    }
    parent.append(this.parent);
    this.#target = this.parent;
  }
  /** 以降の欄を、折りたたみの中に追加する。 */
  details(summary: string): HTMLElement {
    this.#target = detailsBlock(this.parent, summary);
    return this.#target;
  }
  /** run の間だけ、欄を target へ追加する。選択に応じて一部の欄を作り直すときに使う。 */
  within(target: HTMLElement, run: () => void): void {
    const previous = this.#target;
    this.#target = target;
    try {
      run();
    } finally {
      this.#target = previous;
    }
  }
  input(key: string, label: string, value: string | number | boolean, type = "text"): HTMLInputElement {
    const node = this.parent.ownerDocument.createElement("input");
    node.type = type;
    node.value = String(value);
    if (type === "checkbox") node.checked = Boolean(value);
    if (type === "number") node.step = "any";
    this.add(key, label, node);
    return node;
  }
  select(key: string, label: string, options: readonly (readonly [string, string])[], value: string): HTMLSelectElement {
    const node = this.parent.ownerDocument.createElement("select");
    for (const [v, text] of options) {
      const option = node.ownerDocument.createElement("option");
      option.value = v;
      option.textContent = text;
      node.append(option);
    }
    node.value = value;
    this.add(key, label, node);
    return node;
  }
  line(key: "dash" | "headEnd" | "tailEnd", label: string, options: readonly (readonly [string, string])[], value: string): void {
    linePicker(this.select(key, label, options, value), key);
  }
  font(key: string, label: string, value: string): HTMLSelectElement {
    const node = fontPicker(this.parent.ownerDocument, value, this.fonts);
    this.add(key, label, node);
    return node;
  }
  private add(key: string, label: string, node: HTMLInputElement | HTMLSelectElement): void {
    const wrap = node.ownerDocument.createElement("label");
    wrap.textContent = label;
    wrap.className =
      node instanceof node.ownerDocument.defaultView!.HTMLInputElement && node.type === "checkbox" ? "pg-field pg-check" : "pg-field";
    node.setAttribute("aria-label", label);
    node.addEventListener("input", () => this.dirty.add(key));
    node.addEventListener("change", () => this.dirty.add(key));
    wrap.append(node);
    this.#target.append(wrap);
    this.fields.set(key, node);
    if (node instanceof node.ownerDocument.defaultView!.HTMLInputElement) decoratePropertyInput(node);
  }
  value(key: string): string {
    return this.fields.get(key)!.value;
  }
  number(key: string): number {
    const value = this.value(key);
    if (!value.trim() || !Number.isFinite(Number(value))) throw new Error("数値を入力してください");
    const field = this.fields.get(key)!;
    return field instanceof field.ownerDocument.defaultView!.HTMLInputElement ? propertyNumber(field) : Number(value);
  }
  checked(key: string): boolean {
    return (this.fields.get(key) as HTMLInputElement).checked;
  }
  button(label: string, run: () => void): void {
    const button = this.parent.ownerDocument.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.className = "pg-apply";
    button.onclick = run;
    this.#target.append(button);
  }
  onChange(run: (event: Event) => void): void {
    this.parent.addEventListener("change", (event) => {
      if ([...this.fields].some(([key, field]) => this.dirty.has(key) && !field.checkValidity())) return;
      run(event);
    });
  }
}
