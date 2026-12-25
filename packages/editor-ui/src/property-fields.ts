import type { FontChoiceOptions } from "@ptica/canvas";
import { type Color, OperationError, resolveColor, type Theme } from "@ptica/core/app-api";
import { applyColorEdit } from "@ptica/core/engine";
import { colorEdit, enableColorAlpha } from "./color-picker.ts";
import { fontPicker } from "./font-picker.ts";
import { linePicker } from "./line-picker.ts";
import { decoratePropertyInput, propertyNumber } from "./property-controls.ts";

/**
 * A fold for settings that are rarely used. Its fields stay in the DOM while it is closed, and the section that holds it
 * handles their changes. data-details names it by its summary.
 *
 * @param key The key by which the format panel remembers whether the user left the fold open. Give one that does not
 * depend on the wording, such as the index of a chart series whose name can repeat. It defaults to the summary.
 */
export function detailsBlock(parent: HTMLElement, summary: string, key = summary): HTMLElement {
  const doc = parent.ownerDocument;
  const details = doc.createElement("details");
  details.className = "pg-details";
  details.dataset.details = summary;
  const head = doc.createElement("summary");
  head.textContent = summary;
  head.dataset.fieldKey = key;
  const body = doc.createElement("div");
  body.className = "pg-details-body";
  details.append(head, body);
  parent.append(details);
  return body;
}

export interface FieldOptions {
  /** Span the whole row of the section. */
  wide?: boolean;
  /** false: a change of the field leaves the panel as it is, for a value that a button applies or a field that rebuilds the panel itself. */
  rebuildOnChange?: boolean;
  /** The visible text, when it is shorter than the label. The label stays the accessible name and the tooltip. */
  caption?: string;
  /** An empty number field has a meaning, such as a limit that is chosen automatically. Read it with value(). */
  mayBeEmpty?: boolean;
}
type Field = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

/**
 * Why a field holds no value to apply, in the words of the editor UI, or undefined when it holds one: a number field
 * that is empty or not a number, or a field that fails its HTML validation.
 */
export function fieldProblem(field: Field): string | undefined {
  const { validity } = field;
  const input = field instanceof field.ownerDocument.defaultView!.HTMLInputElement ? field : undefined;
  if (validity.badInput || (input?.type === "number" && !isNumber(input.value) && !(input.value === "" && mayBeEmpty.has(input))))
    return "数値を入力してください";
  if (validity.valueMissing) return "値を入力してください";
  if (input && (validity.rangeUnderflow || validity.rangeOverflow)) {
    const { min, max } = input;
    return min && max
      ? `${min}〜${max} の範囲で入力してください`
      : min
        ? `${min} 以上の値を入力してください`
        : `${max} 以下の値を入力してください`;
  }
  if (input && validity.stepMismatch) return `${input.step} 単位で入力してください`;
  return validity.valid ? undefined : field.validationMessage;
}
/** The number fields for which an empty value is a value of its own. */
const mayBeEmpty = new WeakSet<HTMLInputElement>();

/** Says below a field why its value cannot be taken, or takes that away when problem is undefined. */
export function showFieldProblem(field: HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement, problem: string | undefined): void {
  const shown = problems.get(field);
  if (problem === undefined) {
    shown?.remove();
    problems.delete(field);
    field.removeAttribute("aria-invalid");
    field.removeAttribute("aria-describedby");
    return;
  }
  const node = shown ?? field.ownerDocument.createElement("span");
  if (node.textContent !== problem) node.textContent = problem;
  if (shown) return;
  node.id = `pg-field-problem-${++nextProblem}`;
  node.className = "pg-field-problem";
  node.setAttribute("role", "alert");
  problems.set(field, node);
  const label = field.closest("label");
  if (label) label.append(node);
  else (field.closest(".pg-number-control") ?? field).after(node);
  field.setAttribute("aria-invalid", "true");
  field.setAttribute("aria-describedby", node.id);
}
const problems = new WeakMap<Field, HTMLElement>();
let nextProblem = 0;

const isNumber = (value: string) => value.trim() !== "" && Number.isFinite(Number(value));

const keepPanel = new WeakSet<EventTarget>();
/** Whether a change event of target leaves the format panel as it is. */
export function keepsPanel(target: EventTarget | null): boolean {
  return !!target && keepPanel.has(target);
}

/**
 * The fields of one section, with their values and the keys of the fields that changed, so that a change passes only
 * those to the document. The format panel finds a field again after it redraws by its key, not by its label, so a key
 * needs to be unique only in its section, and two fields may share a label.
 */
export class PropertyFields {
  readonly dirty = new Set<string>();
  readonly fields = new Map<string, HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>();
  /** The values that the document had when the fields were drawn. */
  readonly #drawn = new Map<string, string>();
  readonly parent: HTMLElement;
  /** 欄を追加する先。details() の後はその中に追加する。 */
  #target: HTMLElement;
  private readonly fonts: FontChoiceOptions;
  /** The heading of the section, when it has a title. */
  readonly heading: HTMLHeadingElement | undefined;
  constructor(parent: HTMLElement, title?: string, fonts: FontChoiceOptions = {}) {
    this.fonts = fonts;
    this.parent = parent.ownerDocument.createElement("section");
    this.parent.className = "pg-fields";
    if (title) {
      const heading = parent.ownerDocument.createElement("h3");
      heading.textContent = title;
      this.parent.append(heading);
      this.heading = heading;
    } else this.heading = undefined;
    parent.append(this.parent);
    this.#target = this.parent;
  }
  /** Add the next fields to a fold. key is as for detailsBlock. */
  details(summary: string, key?: string): HTMLElement {
    this.#target = detailsBlock(this.parent, summary, key);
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
  input(key: string, label: string, value: string | number | boolean, type = "text", options: FieldOptions = {}): HTMLInputElement {
    const node = this.parent.ownerDocument.createElement("input");
    node.type = type;
    node.value = String(value);
    if (type === "checkbox") node.checked = Boolean(value);
    if (type === "number") node.step = "any";
    this.add(key, label, node, options);
    return node;
  }
  select(
    key: string,
    label: string,
    options: readonly (readonly [string, string])[],
    value: string,
    fieldOptions: FieldOptions = {},
  ): HTMLSelectElement {
    const node = this.parent.ownerDocument.createElement("select");
    for (const [v, text] of options) {
      const option = node.ownerDocument.createElement("option");
      option.value = v;
      option.textContent = text;
      node.append(option);
    }
    node.value = value;
    this.add(key, label, node, fieldOptions);
    return node;
  }
  textarea(key: string, label: string, value: string, options: FieldOptions & { rows?: number } = {}): HTMLTextAreaElement {
    const node = this.parent.ownerDocument.createElement("textarea");
    node.value = value;
    if (options.rows) node.rows = options.rows;
    this.add(key, label, node, options);
    return node;
  }
  /** A color field that opens the editor's color panel (theme colors, recent colors, opacity). */
  color(key: string, label: string, color: Color, theme: Theme): HTMLInputElement {
    const node = this.input(key, label, `#${resolveColor(color, theme)}`, "color");
    enableColorAlpha(node, color);
    return node;
  }
  /** The color after a change event of the color field key, or undefined when the event did not change it. */
  changedColor(key: string, event: Event | undefined, previous: Color): Color | undefined {
    const edit = colorEdit(event, this.fields.get(key) as HTMLInputElement);
    return edit && edit.kind !== "none" ? applyColorEdit(previous, edit) : undefined;
  }
  line(
    key: "dash" | "headEnd" | "tailEnd",
    label: string,
    options: readonly (readonly [string, string])[],
    value: string,
    fieldOptions: FieldOptions = {},
  ): void {
    linePicker(this.select(key, label, options, value, fieldOptions), key);
  }
  font(key: string, label: string, value: string): HTMLSelectElement {
    const node = fontPicker(this.parent.ownerDocument, value, this.fonts);
    this.add(key, label, node);
    return node;
  }
  private add(key: string, label: string, node: Field, options: FieldOptions = {}): void {
    const wrap = node.ownerDocument.createElement("label");
    wrap.textContent = options.caption ?? label;
    if (options.caption) wrap.title = label;
    wrap.className =
      node instanceof node.ownerDocument.defaultView!.HTMLInputElement && node.type === "checkbox" ? "pg-field pg-check" : "pg-field";
    if (options.wide) wrap.classList.add("pg-field-wide");
    if (options.rebuildOnChange === false) keepPanel.add(node);
    if (options.mayBeEmpty) mayBeEmpty.add(node as HTMLInputElement);
    node.setAttribute("aria-label", label);
    node.dataset.fieldKey = key;
    node.addEventListener("input", () => this.dirty.add(key));
    node.addEventListener("change", () => this.dirty.add(key));
    wrap.append(node);
    this.#target.append(wrap);
    this.fields.set(key, node);
    if (node instanceof node.ownerDocument.defaultView!.HTMLInputElement) decoratePropertyInput(node);
    this.#drawn.set(key, node.value);
  }
  value(key: string): string {
    return this.fields.get(key)!.value;
  }
  number(key: string): number {
    const value = this.value(key);
    if (!isNumber(value)) throw new OperationError("invalid-number", `The field ${key} holds no number.`);
    const field = this.fields.get(key)!;
    return field instanceof field.ownerDocument.defaultView!.HTMLInputElement ? propertyNumber(field) : Number(value);
  }
  checked(key: string): boolean {
    return (this.fields.get(key) as HTMLInputElement).checked;
  }
  button(label: string, run: () => void): HTMLButtonElement {
    const button = this.parent.ownerDocument.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.className = "pg-apply";
    button.onclick = run;
    this.#target.append(button);
    return button;
  }
  /**
   * Runs after a field changes, unless it holds no value to apply (see fieldProblem). Another field that holds none
   * counts as unchanged meanwhile, with the value of the document.
   */
  onChange(run: (event: Event) => void): void {
    this.parent.addEventListener("change", (event) => {
      const wrong = [...this.fields].filter(([key, field]) => this.dirty.has(key) && fieldProblem(field));
      if (wrong.some(([, field]) => field === event.target)) return;
      const typed = wrong.map(([key, field]) => [field, field.value, this.#drawn.get(key) ?? ""] as const);
      for (const [key] of wrong) this.dirty.delete(key);
      for (const [field, , drawn] of typed) field.value = drawn;
      try {
        run(event);
      } finally {
        for (const [field, value] of typed) field.value = value;
        for (const [key] of wrong) this.dirty.add(key);
      }
    });
  }
}
