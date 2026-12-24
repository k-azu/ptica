// The contents that several popovers of the bubble have in common: icons of which one holds, and actions.
import { iconButton, type SegmentItem } from "./icon-controls.ts";
import { PropertyFields } from "./property-fields.ts";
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

/** Icons of which one is pressed, as in the panel. None is when value is undefined. */
export function segments<T extends string>(
  host: HTMLElement,
  label: string,
  items: Readonly<Record<T, SegmentItem>>,
  value: T | undefined,
  choose: (value: T) => void,
): void {
  const fields = new PropertyFields(host);
  const select = fields.segments(label, label, items, value);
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
