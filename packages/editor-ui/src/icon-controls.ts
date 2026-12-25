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
  previous: "m15 5-7 7 7 7",
  next: "m9 5 7 7-7 7",
  check: "M5 12.5 9.5 17 19 7.5",
  pickColor: "M13 7l4 4M15 5l4 4-9 9-5 1 1-5zM4 20h.01",
  search: "M10.5 4a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13zM15.5 15.5 20 20",
  edit: "m4 16 11-11 4 4L8 20H4zM13 7l4 4",
  link: "M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1",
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
  bringForward: "M8 8h12v12H8zM4 14V4h10",
  sendBackward: "M4 4h12v12H4zM20 10v10H10",
  shape: "M5 6h14v12H5z",
  textBox: "M5 6h14M12 6v13",
  arrow: "M4 12h16M14 6l6 6-6 6",
  group: "M3 3h4M3 3v4M21 3h-4M21 3v4M3 21h4M3 21v-4M21 21h-4M21 21v-4M7 7h6v6H7zM11 11h6v6h-6z",
  ungroup: "M4 4h7v7H4zM13 13h7v7h-7z",
  chartBar: "M4 20h16M7 20v-7M12 20V5M17 20v-10",
  chartLine: "M4 4v16h16M7 15l4-5 3 3 5-7",
  chartArea: "M4 20h16V9l-5 4-5-7-6 8z",
  chartPie: "M12 3a9 9 0 1 0 9 9h-9zM15 3.5a9 9 0 0 1 5.5 5.5H15z",
  chartDoughnut: "M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18zM12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8zM12 3v5M20 16l-4.5-2",
  chartRadar: "M12 3l9 6.5L17.5 20h-11L3 9.5zM12 8l4.5 3-1.5 5H9l-1.5-5z",
  chartScatter: "M4 4v16h16M8 15h.01M10 9h.01M14 13h.01M16 7h.01M19 11h.01",
  chartBubble: "M4 4v16h16M9.5 12a2.5 2.5 0 1 0 0 5 2.5 2.5 0 0 0 0-5zM16 5a3 3 0 1 0 0 6 3 3 0 0 0 0-6z",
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
  replace: "M4 8h14M14 4l4 4-4 4M20 16H6M10 12l-4 4 4 4",
  crop: "M7 2v15h15M2 7h15v15",
  noBullets: "M5 19 19 5",
  numbers:
    "M10 6h10M10 12h10M10 18h10M4 5l1.5-1v4M3.8 11.2c.6-1 2.4-.8 2.2.5-.1.8-2.2 1.6-2.2 2.3H6M4 16h2l-1.2 1.6c1.6 0 1.6 2.2 0 2.4-.5 0-.8-.2-1-.5",
  bullets: "M9 6h11M9 12h11M9 18h11M4.5 5.6v.8M4.5 11.6v.8M4.5 17.6v.8",
  more: "M5 11.5v1M12 11.5v1M19 11.5v1",
  deleteRow: "M3 8h18v8H3zM9 10l6 4M15 10l-6 4",
  deleteColumn: "M8 3h8v18H8zM10 9l4 6M14 9l-4 6",
} as const;
export type PropertyIconName = keyof typeof paths;
export const isPropertyIcon = (name: string): name is PropertyIconName => name in paths;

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

/** The mark of a field that opens something. */
export function fieldChevron(doc: Document): SVGSVGElement {
  const icon = propertyIcon(doc, "chevron");
  icon.classList.add("pg-chevron");
  return icon;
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

/** A letter as an icon, such as B for bold. */
export function glyph(doc: Document, text: string, style: Partial<CSSStyleDeclaration> = {}): HTMLElement {
  const span = doc.createElement("span");
  span.className = "pg-glyph";
  span.textContent = text;
  span.setAttribute("aria-hidden", "true");
  Object.assign(span.style, style);
  return span;
}

/** One of the values that icons stand for. */
export interface SegmentItem {
  readonly icon: PropertyIconName | (() => Node);
  readonly label: string;
}
/** The values by what stands for each: an icon with a name, or a word. */
export type SegmentItems<T extends string = string> = Readonly<Record<T, SegmentItem | string>>;

/** Shows the options of a select beside each other. The select stays: it holds the value and sends its change event. */
export function iconSegments(select: HTMLSelectElement, items: SegmentItems): HTMLElement {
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
    if (item === undefined) continue;
    const { label, icon } = typeof item === "string" ? { label: item, icon: () => doc.createTextNode(item) } : item;
    const button = iconButton(doc, label, typeof icon === "string" ? icon : [icon()], () => choose(option.value));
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
  label.className = "pg-toggle";
  const name = input.getAttribute("aria-label") ?? "";
  label.title = tooltip(input.ownerDocument, mixed ? `${name}（混在）` : name, keys);
  label.replaceChildren(input, content);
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

/** The ways to align text, for the panel and the bubble. */
export const TEXT_ALIGN_ITEMS = {
  left: { icon: "textLeft", label: "左揃え" },
  center: { icon: "textCenter", label: "中央揃え" },
  right: { icon: "textRight", label: "右揃え" },
  justify: { icon: "textJustify", label: "両端揃え" },
} as const;
export const TEXT_ANCHOR_ITEMS = {
  top: { icon: "anchorTop", label: "上に寄せる" },
  middle: { icon: "anchorMiddle", label: "上下の中央" },
  bottom: { icon: "anchorBottom", label: "下に寄せる" },
} as const;
