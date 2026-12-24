import type { FontChoiceOptions } from "@ptica/canvas";
import { type Color, OperationError, resolveColor, type Theme } from "@ptica/core/app-api";
import { applyColorEdit } from "@ptica/core/engine";
import { colorEdit, colorField, enableColorAlpha, markColorMixed } from "./color-field.ts";
import { fontPicker } from "./font-picker.ts";
import { iconSegments, type SegmentItem } from "./icon-controls.ts";
import { listSelect } from "./list.ts";
import { dragNumber, isNumberField, type NumberFieldOptions, numberBar, numberField, numberProblem, typedNumber } from "./number-field.ts";
import type { UnitName } from "./units.ts";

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
  /** Put the name above the field, which then takes the whole row. */
  wide?: boolean;
  /** false: a change of the field leaves the panel as it is, for a value that a button applies or a field that rebuilds the panel itself. */
  rebuildOnChange?: boolean;
  /**
   * The visible name, when it is shorter than the label. The label stays the accessible name and the tooltip. In a row the
   * name stands inside the field, and "" leaves it to the name of the row.
   */
  caption?: string;
  /** The values of the selection differ. The field says so, and a change gives all of them the same value. */
  mixed?: boolean;
}
export interface SelectOptions extends FieldOptions {
  /** A picture for each value, in the field and in its list. */
  picture?: (value: string, doc: Document) => Node;
  /** What to call a value of the document that is not among the options. It is offered first until a person chooses another. */
  unlisted?: string;
}
type Field = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

/**
 * Why a field holds no value to apply, in the words of the editor UI, or undefined when it holds one: a number field with
 * no number or one out of its limits, or a field that fails its HTML validation.
 */
export function fieldProblem(field: Field): string | undefined {
  if (isNumberField(field)) return numberProblem(field);
  const { validity } = field;
  if (validity.valueMissing) return "値を入力してください";
  return validity.valid ? undefined : field.validationMessage;
}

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
  const row = field.closest(".pg-row") ?? field.closest("label");
  if (row) row.append(node);
  else (field.closest(".pg-control") ?? field).after(node);
  field.setAttribute("aria-invalid", "true");
  field.setAttribute("aria-describedby", node.id);
}
const problems = new WeakMap<Field, HTMLElement>();
let nextProblem = 0;

const keepPanel = new WeakSet<EventTarget>();
/** Whether a change event of target leaves the format panel as it is. */
export function keepsPanel(target: EventTarget | null): boolean {
  return !!target && keepPanel.has(target);
}

/** Escape gives a field back what it had before the person typed. Another Escape goes on to what is around the field. */
function restoreOnEscape(field: HTMLInputElement | HTMLTextAreaElement): void {
  let before = field.value;
  // The two element types have no common signature for the listener.
  const node: HTMLElement = field;
  field.addEventListener("change", () => {
    // A value that is refused stays in the field, and Escape still gives back the one before it.
    if (!fieldProblem(field)) before = field.value;
  });
  node.addEventListener("keydown", (event) => {
    if (event.key !== "Escape" || event.isComposing || field.value === before) return;
    event.preventDefault();
    event.stopPropagation();
    field.value = before;
    field.dispatchEvent(new field.ownerDocument.defaultView!.Event("input", { bubbles: true }));
    if (field instanceof field.ownerDocument.defaultView!.HTMLInputElement) field.select();
  });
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
  /** Where the next fields go: the section, a fold or a row. */
  #target: HTMLElement;
  #inRow = false;
  readonly #fonts: FontChoiceOptions;
  readonly #doc: Document;
  /** The heading of the section, when it has a title. */
  readonly heading: HTMLHeadingElement | undefined;
  constructor(parent: HTMLElement, title?: string, fonts: FontChoiceOptions = {}) {
    this.#fonts = fonts;
    this.#doc = parent.ownerDocument;
    this.parent = this.#doc.createElement("div");
    this.parent.className = "pg-fields";
    if (title) {
      const heading = this.#doc.createElement("h4");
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
  /** Adds the fields that run makes to target, such as a part that shows only for some values. */
  within(target: HTMLElement, run: () => void): void {
    const previous = [this.#target, this.#inRow] as const;
    [this.#target, this.#inRow] = [target, false];
    try {
      run();
    } finally {
      [this.#target, this.#inRow] = previous;
    }
  }
  /** Adds nodes of another kind, such as a bar of buttons. */
  append(...nodes: Node[]): void {
    this.#target.append(...nodes);
  }
  /**
   * Puts the fields that run makes beside each other behind one name, which changes the first number when it is dragged.
   * Without a name they take the whole width.
   */
  row(name: string, run: () => void): HTMLElement {
    const row = this.#doc.createElement("div");
    row.className = "pg-field pg-row";
    const caption = this.#name(name);
    const parts = this.#doc.createElement("div");
    parts.className = "pg-row-fields";
    row.append(...(name ? [caption] : []), parts);
    this.#target.append(row);
    this.within(parts, () => {
      this.#inRow = true;
      run();
    });
    // A group of icons that is alone in the row, or a control that has its name, says what the row would.
    const alone = parts.childElementCount === 1 && parts.firstElementChild!.hasAttribute("role");
    if (!alone && ![...parts.querySelectorAll("[aria-label]")].some((control) => control.getAttribute("aria-label") === name)) {
      row.setAttribute("role", "group");
      if (name) row.setAttribute("aria-label", name);
    }
    const first = parts.querySelector<HTMLInputElement>(".pg-number > input");
    if (name && first && !first.closest(".pg-number")!.querySelector(".pg-field-prefix")) dragNumber(caption, first);
    return row;
  }
  /** Puts the icons that run makes into one frame, which wide lets take the whole row. */
  joined(run: () => void, wide = false): void {
    const frame = this.#doc.createElement("span");
    frame.className = wide ? "pg-joined pg-joined-wide" : "pg-joined";
    this.#target.append(frame);
    this.within(frame, run);
  }
  input(key: string, label: string, value: string, type: "text" | "url" = "text", options: FieldOptions = {}): HTMLInputElement {
    const node = this.#doc.createElement("input");
    node.type = type;
    node.value = value;
    this.#add(key, label, node, options);
    restoreOnEscape(node);
    return node;
  }
  /** A number of the document in the unit that the person reads. Read it with stored(). */
  number(key: string, label: string, stored: number | undefined, options: NumberFieldOptions & FieldOptions = {}): HTMLInputElement {
    const node = this.#doc.createElement("input");
    this.#add(key, label, node, options, () => numberField(node, stored, options));
    restoreOnEscape(node);
    return node;
  }
  /** A number between two limits, with a bar to drag. */
  bar(key: string, label: string, stored: number | undefined, options: NumberFieldOptions & FieldOptions = {}): HTMLInputElement {
    const name = options.caption ?? label;
    let field: HTMLInputElement;
    this.row(name, () => {
      field = this.number(key, label, stored, { ...options, caption: "" });
      const control = field.closest("label")!;
      control.classList.add("pg-number-short");
      control.before(numberBar(field, name));
    });
    return field!;
  }
  check(key: string, label: string, value: boolean, options: FieldOptions = {}): HTMLInputElement {
    const node = this.#doc.createElement("input");
    node.type = "checkbox";
    node.checked = value;
    if (options.mixed) node.indeterminate = true;
    this.#add(key, label, node, options);
    return node;
  }
  select(
    key: string,
    label: string,
    choices: readonly (readonly [string, string])[],
    value: string,
    { picture, unlisted, ...options }: SelectOptions = {},
  ): HTMLSelectElement {
    const node = this.#doc.createElement("select");
    const add = (value: string, text: string) => {
      const option = this.#doc.createElement("option");
      option.value = value;
      option.textContent = text;
      node.append(option);
      return option;
    };
    if (options.mixed) add("", "混在").disabled = true;
    else if (!choices.some(([own]) => own === value)) add(value, unlisted ?? value);
    for (const [value, text] of choices) add(value, text);
    node.value = options.mixed ? "" : value;
    this.#add(key, label, node, options, () => listSelect(node, { ...(picture && { picture }) }));
    return node;
  }
  /** Icons of which one holds. Put them in a row, which names them. */
  segments<T extends string>(key: string, label: string, items: Readonly<Record<T, SegmentItem>>, value: T | undefined): HTMLSelectElement {
    const node = this.#doc.createElement("select");
    for (const own of Object.keys(items)) {
      const option = this.#doc.createElement("option");
      option.value = option.textContent = own;
      node.append(option);
    }
    node.value = value ?? "";
    node.setAttribute("aria-label", label);
    this.#target.append(node);
    this.#keep(key, node);
    iconSegments(node, items);
    return node;
  }
  textarea(key: string, label: string, value: string, options: FieldOptions & { rows?: number } = {}): HTMLTextAreaElement {
    const node = this.#doc.createElement("textarea");
    node.value = value;
    if (options.rows) node.rows = options.rows;
    this.#add(key, label, node, { wide: true, ...options });
    restoreOnEscape(node);
    return node;
  }
  /** A color field that opens the color popover of the editor. */
  color(
    key: string,
    label: string,
    color: Color | undefined,
    theme: Theme,
    options: FieldOptions & {
      /** The color cannot have an opacity. */
      opaque?: boolean;
    } = {},
  ): HTMLInputElement {
    const node = this.#doc.createElement("input");
    node.type = "color";
    node.value = `#${color ? resolveColor(color, theme) : "ffffff"}`;
    if (!options.opaque) enableColorAlpha(node, color);
    this.#add(key, label, node, options, () => colorField(node, theme));
    if (options.mixed) markColorMixed(node);
    return node;
  }
  /** The color after a change event of the color field key, or undefined when the event did not change it. */
  changedColor(key: string, event: Event | undefined, previous: Color): Color | undefined {
    const edit = colorEdit(event, this.fields.get(key) as HTMLInputElement);
    return edit && edit.kind !== "none" ? applyColorEdit(previous, edit) : undefined;
  }
  font(key: string, label: string, value: string, options: FieldOptions = {}): HTMLSelectElement {
    const node = fontPicker(this.#doc, value, this.#fonts, options.mixed);
    this.#add(key, label, node, options, () => listSelect(node, { search: true }));
    return node;
  }
  #name(text: string): HTMLElement {
    const name = this.#doc.createElement("span");
    name.className = "pg-field-name";
    name.textContent = text;
    return name;
  }
  /** dress puts the parts around the control that is already in its place. */
  #add(key: string, label: string, node: Field, options: FieldOptions, dress?: () => HTMLElement): void {
    const wrap = this.#doc.createElement("label");
    const caption = options.caption ?? (this.#inRow ? "" : label);
    if (caption !== label) wrap.title = label;
    const checks = node instanceof this.#doc.defaultView!.HTMLInputElement && node.type === "checkbox";
    wrap.className = checks ? "pg-field pg-check" : "pg-field";
    if (options.wide) wrap.classList.add("pg-field-wide");
    if (options.rebuildOnChange === false) keepPanel.add(node);
    node.setAttribute("aria-label", label);
    const name = this.#name(caption);
    wrap.append(...(checks ? [node, name] : [...(caption ? [name] : []), node]));
    this.#target.append(wrap);
    this.#keep(key, node);
    const control = dress?.();
    if (isNumberField(node) && caption) {
      if (this.#inRow) {
        name.classList.add("pg-field-prefix");
        control!.prepend(name);
      }
      dragNumber(name, node);
    }
    this.#drawn.set(key, node.value);
  }
  /** Notes which fields the person changes. */
  #keep(key: string, node: Field): void {
    node.dataset.fieldKey = key;
    this.fields.set(key, node);
    node.addEventListener("input", () => {
      if (node.value === this.#drawn.get(key) && !["checkbox", "color"].includes(node.type)) this.dirty.delete(key);
      else this.dirty.add(key);
    });
    node.addEventListener("change", () => this.dirty.add(key));
  }
  value(key: string): string {
    return this.fields.get(key)!.value;
  }
  /** The number of a field as the document stores it. A field that did not change gives the exact value of the document. */
  stored(key: string): number {
    const typed = this.typed(key);
    if (!typed) throw new OperationError("invalid-number", `The field ${key} holds no number.`);
    return typed.stored;
  }
  /** As stored, with the unit that the number was typed in, or undefined for an empty field. */
  typed(key: string): { stored: number; unit: UnitName } | undefined {
    return typedNumber(this.fields.get(key) as HTMLInputElement);
  }
  checked(key: string): boolean {
    return (this.fields.get(key) as HTMLInputElement).checked;
  }
  button(label: string, run: () => void): HTMLButtonElement {
    return this.#button(label, "pg-button", run);
  }
  /** A command that reads as a link, such as one that goes elsewhere or puts something back. */
  link(label: string, run: () => void): HTMLButtonElement {
    return this.#button(label, "pg-link", run);
  }
  #button(label: string, className: string, run: () => void): HTMLButtonElement {
    const button = this.#doc.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.className = className;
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
