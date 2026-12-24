// The one field for numbers: with its unit inside, steps by the arrow keys, a list of common values, and a name to drag.
import { fieldChevron, iconButton } from "./icon-controls.ts";
import { attachList, type ListItem, openList } from "./list.ts";
import { followDrag, onEscape, PropertyEditSession } from "./property-edit.ts";
import { shownNumber, storedNumber, UNITS, type UnitName, withUnit } from "./units.ts";

interface Range {
  /** The limits, in the unit. */
  readonly min?: number | undefined;
  readonly max?: number | undefined;
}
export interface NumberFieldOptions extends Range {
  readonly unit?: UnitName;
  /** The unit that the person can type after the number in place of it, such as pt for a line spacing in %. */
  readonly or?: Range & { readonly unit: UnitName };
  /** Takes whole numbers alone. */
  readonly whole?: boolean;
  readonly step?: number;
  /** What an empty field means, such as 自動. Without it the field needs a number. */
  readonly empty?: string;
  /** The values of the selection differ. */
  readonly mixed?: boolean;
  /** Common values, in the unit or as they are typed. The person can type others. */
  readonly list?: readonly (number | ListItem)[];
}

interface NumberState {
  readonly options: NumberFieldOptions;
  /** The unit of a number that is typed without one. */
  readonly unit: UnitName;
  /** What the field showed when it was drawn, for the exact value of the document. */
  readonly drawn: { readonly text: string; readonly stored: number | undefined };
}
const states = new WeakMap<HTMLInputElement, NumberState>();

/** Whether the field holds a number, and not other text. */
export const isNumberField = (field: Element): field is HTMLInputElement => states.has(field as HTMLInputElement);

interface Typed {
  readonly value: number;
  readonly unit: UnitName;
}
/** What was typed: a number with its unit, "empty", or undefined for anything else. Full-width characters count as well. */
function parse(field: HTMLInputElement, typed = field.value): Typed | "empty" | undefined {
  const { options, unit } = states.get(field)!;
  const text = typed.normalize("NFKC").replaceAll("−", "-").replaceAll(",", "").trim();
  if (!text) return "empty";
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+))\s*(\D*)$/u.exec(text);
  if (!match) return undefined;
  const value = Number(match[1]);
  const suffix = match[2]!.trim().toLowerCase().replace("度", "°");
  if (!suffix) return { value, unit };
  const other = [unit, options.or?.unit].find((name) => name && UNITS[name].suffix === suffix);
  return other && { value, unit: other };
}

function rangeOf(field: HTMLInputElement, unit: UnitName): Range {
  const { options } = states.get(field)!;
  return options.or?.unit === unit ? options.or : options;
}

/** Why the field holds no number to apply, in the words of the person, or undefined when it holds one. */
export function numberProblem(field: HTMLInputElement): string | undefined {
  const { options } = states.get(field)!;
  const typed = parse(field);
  if (typed === "empty") return options.empty === undefined ? "数値を入力してください" : undefined;
  if (!typed) return "数値を入力してください";
  if (options.whole && !Number.isInteger(typed.value)) return "整数を入力してください";
  const { min = -Infinity, max = Infinity } = rangeOf(field, typed.unit);
  if (typed.value >= min && typed.value <= max) return undefined;
  const { unit } = typed;
  if (Number.isFinite(min) && Number.isFinite(max)) return `${min}〜${withUnit(String(max), unit)} の範囲で入力してください`;
  return Number.isFinite(min)
    ? `${withUnit(String(min), unit)} 以上の値を入力してください`
    : `${withUnit(String(max), unit)} 以下の値を入力してください`;
}

/**
 * The number as the document stores it, with the unit it was typed in, or undefined for an empty field. A field that the
 * person did not change gives the exact value, not the rounded one it shows.
 */
export function typedNumber(field: HTMLInputElement): { stored: number; unit: UnitName } | undefined {
  const { drawn, unit } = states.get(field)!;
  if (field.value === drawn.text) return drawn.stored === undefined ? undefined : { stored: drawn.stored, unit };
  const typed = parse(field);
  if (!typed || typed === "empty") return undefined;
  return { stored: typed.unit === "number" ? typed.value : storedNumber(typed.value, typed.unit), unit: typed.unit };
}

function send(field: HTMLInputElement, text: string): void {
  if (field.value === text) return;
  const { Event } = field.ownerDocument.defaultView!;
  field.value = text;
  field.dispatchEvent(new Event("input", { bubbles: true }));
  field.dispatchEvent(new Event("change", { bubbles: true }));
}

const same = (one: Typed | "empty" | undefined, other: Typed | "empty" | undefined): boolean =>
  !!one && !!other && one !== "empty" && other !== "empty" && one.value === other.value && one.unit === other.unit;
const written = (field: HTMLInputElement, { value, unit }: Typed): string =>
  unit === states.get(field)!.unit ? String(value) : withUnit(String(value), unit);

/** The number that the field holds moved by some steps, within the limits. */
function stepped(field: HTMLInputElement, from: Typed, steps: number): string {
  const { options } = states.get(field)!;
  const { min = -Infinity, max = Infinity } = rangeOf(field, from.unit);
  const step = options.step ?? UNITS[from.unit].step;
  const value = Number((from.value + steps * step).toPrecision(12));
  return written(field, { value: Math.max(min, Math.min(max, value)), unit: from.unit });
}

/** Lets a drag to the left or the right on the name of a field change its number, one step for each 2px, or ten with Shift. */
export function dragNumber(name: HTMLElement, field: HTMLInputElement): void {
  name.classList.add("pg-scrub");
  name.addEventListener("pointerdown", (start) => {
    const from = parse(field);
    if (start.button !== 0 || field.disabled || field.readOnly || !from || from === "empty") return;
    start.preventDefault();
    const text = field.value;
    let last = text;
    followDrag(name, start, {
      move: (event) => {
        const steps = Math.trunc((event.clientX - start.clientX) / 2) * (event.shiftKey ? 10 : 1);
        const next = steps ? stepped(field, from, steps) : text;
        if (next === last) return undefined;
        last = next;
        return () => send(field, next);
      },
      restore: () => {
        field.value = text;
      },
      end: (moved) => {
        if (!moved) field.focus();
      },
    });
  });
  // A click on a label also gives its field the focus, which selects nothing after a drag.
  name.addEventListener("click", (event) => event.preventDefault());
}

/**
 * A bar for the number of a field between its limits. The slide follows while it is dragged, a drag is one step of undo,
 * and so are the arrow keys that follow each other. Escape takes the drag back.
 */
export function numberBar(field: HTMLInputElement, label: string): HTMLInputElement {
  const doc = field.ownerDocument;
  const { options, unit } = states.get(field)!;
  const bar = doc.createElement("input");
  bar.type = "range";
  bar.className = "pg-range";
  bar.min = String(options.min ?? 0);
  bar.max = String(options.max ?? 100);
  bar.step = String(options.step ?? UNITS[unit].step);
  bar.setAttribute("aria-label", label);
  bar.disabled = field.disabled;
  const show = () => {
    const typed = parse(field);
    if (typed && typed !== "empty") bar.value = String(typed.value);
    bar.style.setProperty("--pg-range", `${((Number(bar.value) - Number(bar.min)) / (Number(bar.max) - Number(bar.min))) * 100}%`);
  };
  show();
  field.addEventListener("input", show);
  field.addEventListener("change", show);

  let session: PropertyEditSession | undefined;
  let offEscape: (() => void) | undefined;
  let before = "";
  /** Escape ended the drag, and the browser goes on with it until the pointer lets go. */
  let given = false;
  let keys: string | undefined;
  const stop = () => {
    offEscape?.();
    offEscape = session = undefined;
  };
  bar.addEventListener("pointerdown", () => {
    keys = undefined;
    given = false;
  });
  bar.addEventListener("keydown", () => {
    keys ??= `bar-${crypto.randomUUID()}`;
  });
  bar.addEventListener("input", (event) => {
    event.stopPropagation();
    if (given) {
      show();
      return;
    }
    if (!session) {
      before = field.value;
      session = new PropertyEditSession(bar, keys);
      offEscape = onEscape(doc, () => {
        const own = session;
        stop();
        given = true;
        field.value = before;
        own?.cancel();
        show();
      });
    }
    session.update(() => send(field, bar.value));
    show();
  });
  bar.addEventListener("change", (event) => {
    event.stopPropagation();
    const own = session;
    stop();
    given = false;
    own?.end();
    show();
  });
  return bar;
}

/** Turns an input into the field for a number of the document, which is undefined when there is none to show. */
export function numberField(input: HTMLInputElement, stored: number | undefined, options: NumberFieldOptions = {}): HTMLElement {
  const doc = input.ownerDocument;
  const { unit = "number", mixed, empty, list } = options;
  input.type = "text";
  input.inputMode = "decimal";
  input.autocomplete = "off";
  input.value = stored === undefined || mixed ? "" : shownNumber(stored, unit);
  if (mixed || empty !== undefined) input.placeholder = mixed ? "混在" : empty!;
  if (mixed) input.dataset.mixed = "true";
  states.set(input, { options, unit, drawn: { text: input.value, stored: mixed ? undefined : stored } });

  const field = doc.createElement("span");
  field.className = "pg-control pg-number";
  input.replaceWith(field);
  field.append(input);
  const { suffix } = UNITS[unit];
  if (suffix) {
    const node = doc.createElement("span");
    node.className = "pg-number-unit";
    node.setAttribute("aria-hidden", "true");
    node.textContent = suffix;
    field.append(node);
  }
  input.addEventListener("focus", () => input.select());
  input.addEventListener("keydown", (event) => {
    if (event.isComposing || event.ctrlKey || event.metaKey || !["ArrowUp", "ArrowDown"].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    if (event.altKey) {
      if (event.key === "ArrowDown" && list) openList(input);
      return;
    }
    const from = parse(input);
    if (input.disabled || input.readOnly || !from || from === "empty") return;
    send(input, stepped(input, from, (event.key === "ArrowUp" ? 1 : -1) * (event.shiftKey ? 10 : 1)));
  });
  if (list) {
    const items = list.map((item) => (typeof item === "number" ? { value: String(item), label: withUnit(String(item), unit) } : item));
    attachList(input, () => ({
      label: input.getAttribute("aria-label") ?? "",
      items,
      value: items.find((item) => same(parse(input, item.value), parse(input)))?.value,
      choose: (value) => {
        const typed = parse(input, value);
        send(input, typed && typed !== "empty" ? written(input, typed) : value);
      },
    }));
    const open = iconButton(doc, `${input.getAttribute("aria-label") ?? ""}の候補`, [fieldChevron(doc)]);
    open.classList.add("pg-number-list");
    open.tabIndex = -1;
    // The focus stays in the field, and what was typed there is not left.
    open.addEventListener("mousedown", (event) => event.preventDefault());
    open.addEventListener("click", (event) => {
      event.preventDefault();
      openList(input);
    });
    field.append(open);
  }
  return field;
}
