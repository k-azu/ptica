// The contents that several popovers of the bubble have in common: values and options to choose from, and actions.
import { iconButton, iconSegments, type PropertyIconName } from "./icon-controls.ts";
import type { IconItem } from "./table-properties.ts";

/** Moves the focus between the buttons of a list or a grid, in the order of the document. */
function moveByKeys(host: HTMLElement): void {
  host.addEventListener("keydown", (event) => {
    const step = { ArrowDown: 1, ArrowRight: 1, ArrowUp: -1, ArrowLeft: -1, Home: 0, End: 0 }[event.key];
    if (step === undefined) return;
    event.preventDefault();
    const buttons = [...host.querySelectorAll<HTMLButtonElement>("button")];
    const index = buttons.indexOf(host.ownerDocument.activeElement as HTMLButtonElement);
    const next = event.key === "Home" ? 0 : event.key === "End" ? buttons.length - 1 : index + step;
    buttons[(next + buttons.length) % buttons.length]?.focus();
  });
}

function part(host: HTMLElement, className: string, role: string, label: string): HTMLElement {
  const node = host.ownerDocument.createElement("div");
  node.className = className;
  node.setAttribute("role", role);
  node.setAttribute("aria-label", label);
  host.append(node);
  moveByKeys(node);
  return node;
}

export interface BubbleOption {
  readonly value: string;
  readonly label: string;
  readonly picture?: (doc: Document) => Node;
}

/** Options of which one holds. No option is chosen when value is undefined. */
export function optionList(
  host: HTMLElement,
  label: string,
  options: readonly BubbleOption[],
  value: string | undefined,
  choose: (value: string) => void,
): void {
  const list = part(host, "pg-bubble-list", "listbox", label);
  for (const option of options) {
    const button = list.ownerDocument.createElement("button");
    button.type = "button";
    button.setAttribute("role", "option");
    button.setAttribute("aria-selected", String(option.value === value));
    if (option.picture) button.append(option.picture(list.ownerDocument));
    button.append(option.label);
    button.onclick = () => choose(option.value);
    list.append(button);
  }
}

/** Numbers that are used often, below the field for any other. */
export function valueGrid(
  host: HTMLElement,
  label: string,
  values: readonly number[],
  value: number | undefined,
  choose: (value: number) => void,
): void {
  const grid = part(host, "pg-bubble-values", "listbox", label);
  for (const number of values) {
    const button = grid.ownerDocument.createElement("button");
    button.type = "button";
    button.setAttribute("role", "option");
    button.setAttribute("aria-selected", String(number === value));
    button.textContent = String(number);
    button.onclick = () => choose(number);
    grid.append(button);
  }
}

/** Icons of which one is pressed, as in the panel. None is when value is undefined. */
export function segments<T extends string>(
  host: HTMLElement,
  label: string,
  items: Readonly<Record<T, { icon: PropertyIconName | (() => Node); label: string }>>,
  value: T | undefined,
  choose: (value: T) => void,
): void {
  const select = host.ownerDocument.createElement("select");
  select.setAttribute("aria-label", label);
  for (const key of Object.keys(items)) {
    const option = host.ownerDocument.createElement("option");
    option.value = option.textContent = key;
    select.append(option);
  }
  select.value = value ?? "";
  host.append(select);
  iconSegments(select, items);
  select.addEventListener("change", () => choose(select.value as T));
}

function actionButton(doc: Document, { label, icon, disabled, reason, run }: IconItem, done?: () => void): HTMLButtonElement {
  const button = iconButton(doc, label, icon);
  if (disabled) {
    button.setAttribute("aria-disabled", "true");
    if (reason) button.title = `${label}（${reason}）`;
  } else
    button.onclick = () => {
      done?.();
      run?.();
    };
  return button;
}

/** Icons that each do one thing, and may do it again. */
export function actionGrid(host: HTMLElement, label: string, items: readonly IconItem[]): void {
  const grid = part(host, "pg-bubble-actions", "group", label);
  for (const item of items) grid.append(actionButton(grid.ownerDocument, item));
}

/** A menu of actions with their names, which closes with a choice. Null separates the items around it. */
export function actionList(host: HTMLElement, label: string, items: readonly (IconItem | null)[], close: () => void): void {
  const list = part(host, "pg-bubble-list", "menu", label);
  for (const item of items) {
    if (!item) {
      list.append(list.ownerDocument.createElement("hr"));
      continue;
    }
    const button = actionButton(list.ownerDocument, item, close);
    button.setAttribute("role", "menuitem");
    button.append(item.label);
    list.append(button);
  }
}
