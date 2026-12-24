import { type CanvasKeyName, canvasKeys, type KeyPress, keyLabel } from "@ptica/canvas";

type BorderEdge = "top" | "bottom" | "left" | "right" | "horizontal" | "vertical";
/** A 2×2 cell grid with the chosen edges as lines and the rest as dots, as in PowerPoint's Borders menu. */
function borderTargetIcon(edges: readonly BorderEdge[]): string {
  const lines: Record<BorderEdge, string> = {
    top: "M4 4h16",
    bottom: "M4 20h16",
    left: "M4 4v16",
    right: "M20 4v16",
    horizontal: "M4 12h16",
    vertical: "M12 4v16",
  };
  const drawn = new Set(edges);
  const covered = (x: number, y: number) =>
    (y === 4 && drawn.has("top")) ||
    (y === 20 && drawn.has("bottom")) ||
    (y === 12 && drawn.has("horizontal")) ||
    (x === 4 && drawn.has("left")) ||
    (x === 20 && drawn.has("right")) ||
    (x === 12 && drawn.has("vertical"));
  const dots = new Set<string>();
  for (const along of [4, 8, 12, 16, 20])
    for (const across of [4, 12, 20])
      for (const [x, y] of [
        [along, across],
        [across, along],
      ] as const)
        if (!covered(x, y)) dots.add(`M${x} ${y}h.01`);
  return [...edges.map((edge) => lines[edge]), ...dots].join("");
}

const paths = {
  borderNone: borderTargetIcon([]),
  borderAll: borderTargetIcon(["top", "bottom", "left", "right", "horizontal", "vertical"]),
  borderOutside: borderTargetIcon(["top", "bottom", "left", "right"]),
  borderInside: borderTargetIcon(["horizontal", "vertical"]),
  borderTop: borderTargetIcon(["top"]),
  borderBottom: borderTargetIcon(["bottom"]),
  borderLeft: borderTargetIcon(["left"]),
  borderRight: borderTargetIcon(["right"]),
  borderInsideHorizontal: borderTargetIcon(["horizontal"]),
  borderInsideVertical: borderTargetIcon(["vertical"]),
  textLeft: "M4 6h16M4 10h10M4 14h16M4 18h10",
  textCenter: "M4 6h16M7 10h10M4 14h16M7 18h10",
  textRight: "M4 6h16M10 10h10M4 14h16M10 18h10",
  textJustify: "M4 6h16M4 10h16M4 14h16M4 18h16",
  anchorTop: "M4 4h16M9 8h6v8H9z",
  anchorMiddle: "M4 12h4M16 12h4M9 7h6v10H9z",
  anchorBottom: "M4 20h16M9 8h6v8H9z",
  alignLeft: "M4 3v18M8 7h12v4H8zM8 14h7v4H8z",
  alignCenter: "M12 3v18M6 7h12v4H6zM8.5 14h7v4h-7z",
  alignRight: "M20 3v18M4 7h12v4H4zM9 14h7v4H9z",
  alignTop: "M3 4h18M7 8h4v12H7zM14 8h4v7h-4z",
  alignMiddle: "M3 12h18M7 6h4v12H7zM14 8.5h4v7h-4z",
  alignBottom: "M3 20h18M7 4h4v12H7zM14 9h4v7h-4z",
  distributeH: "M4 3v18M20 3v18M10 7h4v10h-4z",
  distributeV: "M3 4h18M3 20h18M7 10h10v4H7z",
  flipH: "M12 3v18M9 7 3 17h6zM15 7l6 10h-6z",
  flipV: "M3 12h18M7 9l10-6v6zM7 15l10 6v-6z",
  rotate: "M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7",
  lineStyle: "M4 6h16M4 12h3M10 12h4M17 12h3M4 18h1M8 18h1M12 18h1M16 18h1M19 18h1",
  chevron: "m7 10 5 5 5-5",
  image: "M3 5h18v14H3zM3 15l5-5 4 4 3-3 6 6M15.5 8.5h.01",
  outdent: "M4 5h16M11 10h9M11 14h9M4 19h16M8 9l-4 3 4 3",
  indent: "M4 5h16M11 10h9M11 14h9M4 19h16M4 9l4 3-4 3",
  plus: "M12 5v14M5 12h14",
  close: "M6 6l12 12M18 6 6 18",
  arrowUp: "M12 20V4M5 11l7-7 7 7",
  arrowDown: "M12 4v16M5 13l7 7 7-7",
  minus: "M5 12h14",
  reverse: "M4 8h15M15 4l4 4-4 4M20 16H5M9 12l-4 4 4 4",
  trash: "M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13",
  bringFront: "M8 8h12v12H8zM4 4h10v3M4 4v10h3",
  sendBack: "M4 4h12v12H4zM20 8v12H8v-3M20 20h-3",
  group: "M3 3h4M3 3v4M21 3h-4M21 3v4M3 21h4M3 21v-4M21 21h-4M21 21v-4M7 7h6v6H7zM11 11h6v6h-6z",
  ungroup: "M4 4h7v7H4zM13 13h7v7h-7z",
  table: "M3 5h18v14H3zM3 10h18M3 15h18M9 5v14M15 5v14",
  fitRows: "M3 5h18v14H3zM3 12h18M12 7v3M12 14v3M10 8.5 12 7l2 1.5M10 15.5l2 1.5 2-1.5",
  distributeRows: "M3 4h18v16H3zM3 9.3h18M3 14.7h18",
  distributeColumns: "M4 3h16v18H4zM9.3 3v18M14.7 3v18",
  mergeCells: "M3 5h18v14H3zM9 5v4M9 15v4M15 5v4M15 15v4M7 12h10M14 10l3 2-3 2M10 10l-3 2 3 2",
  splitCell: "M3 5h18v14H3zM12 5v14M5 12h4M15 12h4",
  rowAbove: "M3 11h18v9H3zM3 15.5h18M12 3v6M9 6h6",
  rowBelow: "M3 4h18v9H3zM3 8.5h18M12 15v6M9 18h6",
  columnLeft: "M11 3h9v18h-9zM15.5 3v18M3 12h6M6 9v6",
  columnRight: "M4 3h9v18H4zM8.5 3v18M15 12h6M18 9v6",
  deleteRow: "M3 8h18v8H3zM9 10l6 4M15 10l-6 4",
  deleteColumn: "M8 3h8v18H8zM10 9l4 6M14 9l-4 6",
} as const;
export type PropertyIconName = keyof typeof paths;

/** A line icon in the current color, size px square. Assistive technology skips it, so its control carries the name. */
export function strokeIcon(doc: Document, d: string, size: number): SVGSVGElement {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  for (const [key, value] of Object.entries({
    viewBox: "0 0 24 24",
    width: String(size),
    height: String(size),
    fill: "none",
    stroke: "currentColor",
    "stroke-width": "1.7",
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "aria-hidden": "true",
  }))
    svg.setAttribute(key, value);
  const path = doc.createElementNS(svg.namespaceURI, "path");
  path.setAttribute("d", d);
  svg.append(path);
  return svg;
}

export function propertyIcon(doc: Document, name: PropertyIconName): SVGSVGElement {
  return strokeIcon(doc, paths[name], 16);
}

/** The keys that do what a control does: a command of the canvas, or a key of another part. */
export type ControlKeys = CanvasKeyName | KeyPress;

/** What a tooltip says of a control: its name, then the keys that do the same. */
export function tooltip(doc: Document, name: string, keys?: ControlKeys): string {
  if (!keys) return name;
  const { platform } = doc.defaultView!.navigator;
  return `${name}　${typeof keys === "string" ? canvasKeys.label(keys, platform) : keyLabel(keys, platform)}`;
}

/** Names a control that shows an icon in place of words: for a screen reader, and in a tooltip with the keys it has. */
export function nameIcon(control: HTMLElement, name: string, keys?: ControlKeys): void {
  control.setAttribute("aria-label", name);
  control.title = tooltip(control.ownerDocument, name, keys);
}

/** A button that shows icons alone. Every one is made here or named by {@link nameIcon}, so none goes without a name. */
export function iconButton(
  doc: Document,
  name: string,
  icons: PropertyIconName | readonly Node[],
  run?: () => void,
  keys?: ControlKeys,
): HTMLButtonElement {
  const button = doc.createElement("button");
  button.type = "button";
  nameIcon(button, name, keys);
  button.append(...(typeof icons === "string" ? [propertyIcon(doc, icons)] : icons));
  if (run) button.addEventListener("click", run);
  return button;
}

/** 文字のアイコン（B・I・U・S）。字形そのものが意味を表すので、SVGではなく文字で描く。 */
export function glyph(doc: Document, text: string, style: Partial<CSSStyleDeclaration> = {}): HTMLElement {
  const span = doc.createElement("span");
  span.className = "pg-glyph";
  span.textContent = text;
  span.setAttribute("aria-hidden", "true");
  Object.assign(span.style, style);
  return span;
}

/**
 * selectを値の受け渡しに残したまま、候補をアイコンのラジオボタンで並べる。
 * 既存の変更処理（selectのchange）をそのまま使えるように、選んだときはselectにchangeを送る。
 */
export function iconSegments(
  select: HTMLSelectElement,
  items: Record<string, { icon: PropertyIconName | (() => Node); label: string }>,
): HTMLElement {
  const doc = select.ownerDocument,
    label = select.getAttribute("aria-label") ?? "";
  const group = doc.createElement("span");
  group.className = "pg-segments";
  group.setAttribute("role", "radiogroup");
  group.setAttribute("aria-label", label);
  group.title = label;
  select.setAttribute("aria-label", `${label}の値`);
  select.hidden = true;
  select.replaceWith(group);
  group.append(select);
  const buttons: HTMLButtonElement[] = [];
  const update = () => {
    for (const button of buttons) {
      const on = button.dataset.value === select.value;
      button.setAttribute("aria-checked", String(on));
      button.tabIndex = on ? 0 : -1;
    }
    if (!buttons.some((b) => b.tabIndex === 0) && buttons[0]) buttons[0].tabIndex = 0;
  };
  const choose = (value: string) => {
    if (select.value === value) return;
    select.value = value;
    update();
    select.dispatchEvent(new doc.defaultView!.Event("change", { bubbles: true }));
  };
  for (const option of select.options) {
    const item = items[option.value];
    if (!item) continue;
    const button = iconButton(doc, item.label, typeof item.icon === "string" ? item.icon : [item.icon()], () => choose(option.value));
    button.setAttribute("role", "radio");
    button.dataset.value = option.value;
    buttons.push(button);
    group.append(button);
  }
  group.addEventListener("keydown", (event) => {
    if (!["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    const index = buttons.indexOf(doc.activeElement as HTMLButtonElement);
    const next = buttons[(index + (["ArrowLeft", "ArrowUp"].includes(event.key) ? -1 : 1) + buttons.length) % buttons.length]!;
    next.focus();
    next.click();
  });
  select.addEventListener("change", update);
  update();
  return group;
}

/**
 * Shows a check box as a toggle button that has an icon or a letter alone. The input and its change event stay. With
 * mixed, the values of the selection differ: the button shows a dash, and a press turns all of them on.
 */
export function iconToggle(
  input: HTMLInputElement,
  content: Node,
  { keys, mixed = false }: { keys?: ControlKeys | undefined; mixed?: boolean } = {},
): HTMLElement {
  const label = input.closest("label") ?? input.ownerDocument.createElement("label");
  if (!input.closest("label")) {
    input.replaceWith(label);
    label.append(input);
  }
  for (const node of [...label.childNodes]) if (node.nodeType === 3) node.remove();
  label.className = "pg-toggle";
  const name = input.getAttribute("aria-label") ?? "";
  label.title = tooltip(input.ownerDocument, mixed ? `${name}（混在）` : name, keys);
  label.append(content);
  if (mixed) {
    input.checked = false;
    input.indeterminate = true;
  }
  input.setAttribute("role", "button");
  const show = () => input.setAttribute("aria-pressed", input.indeterminate ? "mixed" : String(input.checked));
  show();
  input.addEventListener("change", show);
  return label;
}

/** 入力欄の見出しを短い記号にし、正式な名前はaria-labelとtitleに残す。 */
export function shortLabel(input: HTMLElement, text: string | Node): void {
  const label = input.closest("label");
  if (!label) return;
  for (const node of [...label.childNodes]) if (node.nodeType === 3) node.remove();
  label.classList.add("pg-field-inline");
  label.title = input.getAttribute("aria-label") ?? "";
  const prefix = input.ownerDocument.createElement("span");
  prefix.className = "pg-field-prefix";
  prefix.setAttribute("aria-hidden", "true");
  prefix.append(text);
  label.prepend(prefix);
  if (input instanceof input.ownerDocument.defaultView!.HTMLInputElement && input.type === "number") scrubbable(prefix, input);
}

/**
 * Figmaと同じく、欄の前の記号を左右にドラッグして数値を変える。2pxごとに1刻み（Shiftで10刻み）。
 * ドラッグ中は input を、離したときに change を送り、キーボードで入力したときと同じ処理で適用する。
 */
function scrubbable(handle: HTMLElement, input: HTMLInputElement): void {
  handle.classList.add("pg-scrub");
  handle.addEventListener("pointerdown", (event) => {
    if (event.button !== 0 || input.disabled || input.readOnly) return;
    const start = Number(input.value);
    if (!input.value.trim() || !Number.isFinite(start)) return;
    event.preventDefault();
    const doc = input.ownerDocument,
      view = doc.defaultView!;
    const increment = Number(input.dataset.increment ?? (input.step && input.step !== "any" ? input.step : "1"));
    const min = input.min === "" ? -Infinity : Number(input.min),
      max = input.max === "" ? Infinity : Number(input.max);
    const x = event.clientX;
    let moved = false;
    handle.setPointerCapture?.(event.pointerId);
    const move = (e: PointerEvent) => {
      const steps = Math.trunc((e.clientX - x) / 2) * (e.shiftKey ? 10 : 1);
      if (!steps && !moved) return;
      moved = true;
      const next = Math.max(min, Math.min(max, Number((start + steps * increment).toPrecision(12))));
      if (String(next) === input.value) return;
      input.value = String(next);
      input.dispatchEvent(new view.Event("input", { bubbles: true }));
    };
    const end = () => {
      handle.removeEventListener("pointermove", move);
      handle.removeEventListener("pointerup", end);
      handle.removeEventListener("pointercancel", end);
      if (moved && Number(input.value) !== start) input.dispatchEvent(new view.Event("change", { bubbles: true }));
      else input.focus();
    };
    handle.addEventListener("pointermove", move);
    handle.addEventListener("pointerup", end);
    handle.addEventListener("pointercancel", end);
  });
}

/** 共通の小さなポップオーバー。ボタンの下（入らなければ上）に出す。 */
export function attachPopover(trigger: HTMLButtonElement, panel: HTMLElement, onOpen?: () => void): void {
  const doc = trigger.ownerDocument;
  panel.setAttribute("popover", "auto");
  panel.classList.add("pg-popover");
  panel.id ||= `pg-popover-${crypto.randomUUID()}`;
  trigger.setAttribute("aria-haspopup", "dialog");
  trigger.setAttribute("aria-expanded", "false");
  trigger.setAttribute("aria-controls", panel.id);
  trigger.addEventListener("click", () => {
    if (panel.matches(":popover-open")) {
      panel.hidePopover();
      return;
    }
    onOpen?.();
    panel.showPopover();
    const bounds = trigger.getBoundingClientRect(),
      rect = panel.getBoundingClientRect(),
      win = doc.defaultView!;
    const below = bounds.bottom + 6 + rect.height <= win.innerHeight - 8;
    panel.style.left = `${Math.max(8, Math.min(bounds.left, win.innerWidth - rect.width - 8))}px`;
    panel.style.top = `${below ? bounds.bottom + 6 : Math.max(8, bounds.top - 6 - rect.height)}px`;
    panel.querySelector<HTMLElement>("input,select,button")?.focus({ preventScroll: true });
  });
  panel.addEventListener("toggle", () => trigger.setAttribute("aria-expanded", String(panel.matches(":popover-open"))));
  panel.addEventListener("keydown", (event) => {
    if (event.key !== "Escape" || event.defaultPrevented) return;
    event.preventDefault();
    event.stopPropagation();
    panel.hidePopover();
    trigger.focus({ preventScroll: true });
  });
}

/** 横揃え・縦揃えのアイコン。サイドパネルとバブルで同じものを使う。 */
export const TEXT_ALIGN_ITEMS = {
  left: { icon: "textLeft", label: "左揃え" },
  center: { icon: "textCenter", label: "中央揃え" },
  right: { icon: "textRight", label: "右揃え" },
  justify: { icon: "textJustify", label: "両端揃え" },
} as const;
export const TEXT_ANCHOR_ITEMS = {
  top: { icon: "anchorTop", label: "上端揃え" },
  middle: { icon: "anchorMiddle", label: "縦中央揃え" },
  bottom: { icon: "anchorBottom", label: "下端揃え" },
} as const;
