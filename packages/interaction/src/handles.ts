import type { CustomElement } from "@ptica/core/app-api";
import type { GroupElement, ImageElement, ShapeElement, TableCell, TableElement } from "@ptica/core/drawing";
import { connectorLocalPoints, isLineGeometry, shapeGeometry, supportsTransform } from "@ptica/core/engine";
import { formatHandle, type HandleId } from "./handle-id.ts";
import { MARKS } from "./marks.ts";
import type { ShapeAdjustments } from "./shape-adjustments.ts";

/** A handle that resizes, crops, pans or turns an element, or moves an end of a line. */
export type TransformHandle = Exclude<HandleId, { kind: "row" | "column" | "adjust" | "segment" }>;

/** The names and tooltips of the handles, in the language of the UI that shows them. */
export interface HandleLabels {
  /** The name of a transform handle, which is also its tooltip. */
  handle(handle: TransformHandle): string;
  /** The name of the adjustment handle at index of a shape, also its tooltip. vertex is true for a point of a freeform. */
  adjustment(index: number, vertex: boolean): string;
  /** The tooltip of an adjustment handle of a bent connector, which also reroutes the connector. */
  readonly connectorAdjustment: string;
  /** The name of the handle on an end segment of a bent connector, also its tooltip. */
  readonly connectorSegment: string;
  /** The name and the tooltip of the border after the row or column at index, which resizes it. */
  tableBorder(axis: "row" | "column", index: number): { name: string; title: string };
  /** The tooltip of the outer edges of a table, which move it. */
  readonly moveTable: string;
  /** The name of the button under an empty text box that moves it, also its tooltip. */
  readonly moveTextBox: string;
}

/** Where each resize handle sits on the frame, as fractions of its width and height. */
const RESIZE_POINTS = [
  ["nw", 0, 0],
  ["n", 0.5, 0],
  ["ne", 1, 0],
  ["w", 0, 0.5],
  ["e", 1, 0.5],
  ["sw", 0, 1],
  ["s", 0.5, 1],
  ["se", 1, 1],
] as const;

const resizeCursor = (x: number, y: number) =>
  x === 0.5 ? "ns-resize" : y === 0.5 ? "ew-resize" : x === y ? "nwse-resize" : "nesw-resize";

/**
 * Places the handles of an element in its local coordinates, turned and flipped as it is drawn. scale is EMU per CSS
 * px. mode chooses the image's crop handles or the shape's vertex handles in place of the ordinary ones.
 */
export function createHandles(
  doc: Document,
  element: ImageElement | TableElement | ShapeElement | GroupElement | CustomElement,
  options: {
    scale: number;
    zoom?: number;
    mode?: "normal" | "crop" | "vertices";
    adjustments?: ShapeAdjustments | undefined;
    labels: HandleLabels;
  },
): HTMLElement {
  const { scale, zoom = 1, mode = "normal", adjustments, labels } = options;
  const crop = mode === "crop";
  const f = element.frame;
  const host = doc.createElement("div");
  host.dataset.elementId = element.id;
  host.className = "cx-handles";
  host.style.setProperty("--cx-handle-unit", `${1 / zoom}px`);
  Object.assign(host.style, {
    position: "absolute",
    left: `${f.x / scale}px`,
    top: `${f.y / scale}px`,
    width: `${f.cx / scale}px`,
    height: `${f.cy / scale}px`,
    transform: `rotate(${f.rot / 60000}deg) scale(${f.flipH ? -1 : 1}, ${f.flipV ? -1 : 1})`,
    transformOrigin: "center",
  });
  /** A button over the element. With an id it is a handle that a drag holds. */
  const button = (id: HandleId | undefined, label: string, x: number, y: number, cursor: string, width = 12, height = 12) => {
    const node = doc.createElement("button");
    node.type = "button";
    node.setAttribute("aria-label", label);
    node.title = label;
    if (id) node.dataset.handle = formatHandle(id);
    node.dataset.elementId = element.id;
    Object.assign(node.style, {
      position: "absolute",
      pointerEvents: "auto",
      left: `${x - width / 2}px`,
      top: `${y - height / 2}px`,
      width: `${width}px`,
      height: `${height}px`,
      padding: "0",
      boxSizing: "border-box",
      border: `2px solid ${MARKS.accent}`,
      borderRadius: "3px",
      // The handles that crop are filled, to tell them from the ones that resize the same image.
      background: crop ? MARKS.accent : MARKS.halo,
      boxShadow: `0 0 0 1px ${MARKS.halo}`,
      cursor,
    });
    host.append(node);
  };
  const handle = (id: TransformHandle, x: number, y: number, cursor: string, width?: number, height?: number) =>
    button(id, labels.handle(id), x, y, cursor, width, height);
  if (element.type === "table") {
    appendTableBorders(host, element, scale, labels);
    const width = f.cx / scale,
      height = f.cy / scale;
    for (const [edge, left, top, w, h] of [
      ["top", 0, -6, width, 6],
      ["bottom", 0, height, width, 6],
      ["left", -6, 0, 6, height],
      ["right", width, 0, 6, height],
    ] as const) {
      const border = doc.createElement("div");
      border.dataset.tableMove = element.id;
      border.dataset.tableEdge = edge;
      border.title = labels.moveTable;
      Object.assign(border.style, {
        position: "absolute",
        pointerEvents: "auto",
        cursor: "move",
        left: `${left}px`,
        top: `${top}px`,
        width: `${w}px`,
        height: `${h}px`,
      });
      host.append(border);
    }
    for (const [direction, x, y] of RESIZE_POINTS) {
      handle({ kind: "table", direction }, x * width, y * height, resizeCursor(x, y));
      (host.lastElementChild as HTMLElement).style.borderRadius = "50%";
    }
  } else if (element.type === "shape" && isLineGeometry(element.geometry)) {
    const inverse = element.geometry === "lineInv";
    const path = element.connectorPath ? connectorLocalPoints(element) : undefined;
    for (const end of ["start", "end"] as const) {
      handle(
        { kind: "line", end },
        path ? (end === "start" ? path[0]! : path.at(-1)!).x / scale : end === "start" ? 0 : f.cx / scale,
        path ? (end === "start" ? path[0]! : path.at(-1)!).y / scale : (end === "start") === inverse ? f.cy / scale : 0,
        "move",
      );
      const node = host.lastElementChild as HTMLElement;
      node.style.borderRadius = "50%";
      if (element.connections?.[end]) {
        node.dataset.connected = "true";
        node.style.background = MARKS.accent;
      }
    }
  } else if (element.type === "shape" || element.type === "custom") {
    for (const [direction, x, y] of RESIZE_POINTS)
      handle({ kind: "shape", direction }, (x * f.cx) / scale, (y * f.cy) / scale, resizeCursor(x, y));
  } else if (crop) {
    handle({ kind: "pan" }, f.cx / scale / 2, f.cy / scale / 2, "move", 28, 28);
    for (const [edge, x, y] of [
      ["left", 0, 0.5],
      ["right", 1, 0.5],
      ["top", 0.5, 0],
      ["bottom", 0.5, 1],
    ] as const)
      handle({ kind: "crop", edge }, (x * f.cx) / scale, (y * f.cy) / scale, x === 0.5 ? "ns-resize" : "ew-resize");
  } else
    for (const [corner, x, y] of [
      ["nw", 0, 0],
      ["ne", 1, 0],
      ["sw", 0, 1],
      ["se", 1, 1],
    ] as const)
      handle(
        { kind: element.type === "group" ? "group" : "image", direction: corner },
        (x * f.cx) / scale,
        (y * f.cy) / scale,
        x === y ? "nwse-resize" : "nesw-resize",
      );
  if (supportsTransform(element) && !(element.type === "shape" && isLineGeometry(element.geometry)) && !crop) {
    // 回転ハンドルは枠の上辺から線でつなぎ、回転の記号で示す。
    const distance = 28,
      size = 18;
    const stem = doc.createElement("div");
    stem.className = "cx-rotate-stem";
    Object.assign(stem.style, {
      position: "absolute",
      pointerEvents: "none",
      left: `${f.cx / scale / 2 - 0.5}px`,
      top: `${-distance + size / 2}px`,
      width: "1px",
      height: `${distance - size / 2}px`,
      background: MARKS.accent,
      boxShadow: `0 0 0 1px ${MARKS.halo}`,
    });
    host.append(stem);
    handle({ kind: "rotate" }, f.cx / scale / 2, -distance, "grab", size, size);
    const node = host.lastElementChild as HTMLButtonElement;
    Object.assign(node.style, { borderRadius: "50%", display: "grid", placeItems: "center", color: MARKS.accent });
    const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
    for (const [key, value] of Object.entries({
      viewBox: "0 0 24 24",
      width: "12",
      height: "12",
      fill: "none",
      stroke: "currentColor",
      "stroke-width": "2.4",
      "stroke-linecap": "round",
      "stroke-linejoin": "round",
      "aria-hidden": "true",
    }))
      svg.setAttribute(key, value);
    svg.style.pointerEvents = "none";
    const path = doc.createElementNS(svg.namespaceURI, "path");
    path.setAttribute("d", "M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7");
    svg.append(path);
    node.append(svg);
  }
  if (element.type === "shape") {
    if (
      element.textBox &&
      !element.placeholder &&
      !element.pageNumber &&
      element.text?.paragraphs.length === 1 &&
      element.text.paragraphs[0]!.inlines.every((i) => i.type === "text" && !i.text)
    ) {
      const size = 24 / zoom;
      button(undefined, labels.moveTextBox, f.cx / scale / 2, f.cy / scale + Math.max(28 / zoom, 6 + 16 / zoom), "move", size, size);
      const node = host.lastElementChild as HTMLButtonElement;
      node.dataset.elementMove = element.id;
      Object.assign(node.style, {
        borderRadius: "50%",
        display: "grid",
        placeItems: "center",
        color: MARKS.accent,
        left: "calc(50% - 12 * var(--cx-handle-unit))",
        top: "calc(100% + max(16 * var(--cx-handle-unit), 6px + 4 * var(--cx-handle-unit)))",
        width: "calc(24 * var(--cx-handle-unit))",
        height: "calc(24 * var(--cx-handle-unit))",
        borderWidth: "calc(2 * var(--cx-handle-unit))",
        boxShadow: `0 0 0 var(--cx-handle-unit) ${MARKS.halo}`,
      });
      const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
      for (const [key, value] of Object.entries({
        viewBox: "0 0 24 24",
        width: String(16 / zoom),
        height: String(16 / zoom),
        fill: "none",
        stroke: "currentColor",
        "stroke-width": "2",
        "aria-hidden": "true",
      }))
        svg.setAttribute(key, value);
      svg.style.pointerEvents = "none";
      svg.style.width = "calc(16 * var(--cx-handle-unit))";
      svg.style.height = "calc(16 * var(--cx-handle-unit))";
      const path = doc.createElementNS(svg.namespaceURI, "path");
      path.setAttribute("d", "M12 3v18M3 12h18M9 6l3-3 3 3M9 18l3 3 3-3M6 9l-3 3 3 3M18 9l3 3-3 3");
      svg.append(path);
      node.append(svg);
    }
    if (shapeGeometry(element).startsWith("bentConnector")) {
      const points = connectorLocalPoints(element);
      // 内側の辺は既存の調整ハンドルを使い、両端の辺にも迂回の入口を置く。
      for (const segment of new Set([0, points.length - 2])) {
        const a = points[segment]!,
          b = points[segment + 1]!;
        if (a.x === b.x && a.y === b.y) continue;
        button(
          { kind: "segment", index: segment },
          labels.connectorSegment,
          (a.x + b.x) / (2 * scale),
          (a.y + b.y) / (2 * scale),
          "move",
          10 / zoom,
          10 / zoom,
        );
        const node = host.lastElementChild as HTMLElement;
        node.dataset.connectorRoute = "";
        node.style.borderRadius = "50%";
      }
    }
    for (const h of adjustments?.handles(element) ?? []) {
      if (h.kind === "vertex" && mode !== "vertices") continue;
      button({ kind: "adjust", index: h.index }, labels.adjustment(h.index, h.kind === "vertex"), h.x / scale, h.y / scale, "move");
      const node = host.lastElementChild as HTMLButtonElement;
      if (shapeGeometry(element).startsWith("bentConnector")) {
        node.dataset.connectorRoute = "";
        node.title = labels.connectorAdjustment;
      }
      node.style.background = MARKS.adjust;
      node.style.border = `1px solid ${MARKS.adjustEdge}`;
      node.style.borderRadius = "50%";
    }
  }
  return host;
}

/** 罫線の書式によらずセル境界を操作できるようにし、結合で消えた境界だけを除く。 */
function appendTableBorders(host: HTMLElement, table: TableElement, scale: number, labels: HandleLabels): void {
  const rows = table.rows.map((r) => r.height).length,
    columns = table.columns.map((c) => c.width).length;
  const grid = Array.from({ length: rows }, () => Array<TableCell>(columns));
  for (const cell of table.cells)
    for (let row = cell.row; row < cell.row + cell.rowSpan; row++)
      for (let column = cell.column; column < cell.column + cell.columnSpan; column++) grid[row]![column] = cell;
  const positions = (sizes: number[]) => {
    const result = [0];
    for (const size of sizes) result.push(result.at(-1)! + size / scale);
    return result;
  };
  const xs = positions(table.columns.map((c) => c.width)),
    ys = positions(table.rows.map((r) => r.height));
  for (const axis of ["column", "row"] as const) {
    const vertical = axis === "column";
    const along = vertical ? ys : xs,
      across = vertical ? xs : ys;
    for (let index = 0; index < across.length - 1; index++) {
      const last = index === across.length - 2;
      let start: number | null = null;
      for (let segment = 0; segment < along.length; segment++) {
        const a = segment < along.length - 1 ? (vertical ? grid[segment]![index]! : grid[index]![segment]!) : undefined;
        const b = !last && segment < along.length - 1 ? (vertical ? grid[segment]![index + 1]! : grid[index + 1]![segment]!) : undefined;
        const boundary = a && (last || (b && a !== b));
        if (boundary && start === null) start = segment;
        if (!boundary && start !== null) {
          // 外枠と端のハンドルを優先し、端点の4pxには内側の操作領域を置かない。
          const from = along[start]! + 4,
            length = along[segment]! - 4 - from;
          if (length > 0) {
            const border = host.ownerDocument.createElement("button");
            border.type = "button";
            border.tabIndex = -1;
            border.dataset.handle = formatHandle({ kind: axis, index });
            border.dataset.tableBorder = border.dataset.handle;
            border.dataset.elementId = table.id;
            const { name, title } = labels.tableBorder(axis, index);
            border.title = title;
            border.setAttribute("aria-label", name);
            Object.assign(border.style, {
              position: "absolute",
              pointerEvents: "auto",
              cursor: vertical ? "col-resize" : "row-resize",
              border: "0",
              padding: "0",
              background: "transparent",
              // 外枠の外側は移動に使うため、右端・下端のサイズ変更は内側で受ける。
              left: `${vertical ? across[index + 1]! - (last ? 6 : 3) : from}px`,
              top: `${vertical ? from : across[index + 1]! - (last ? 6 : 3)}px`,
              width: `${vertical ? 6 : length}px`,
              height: `${vertical ? length : 6}px`,
            });
            border.addEventListener("pointerenter", () => {
              border.style.background = `${MARKS.accent}33`;
            });
            border.addEventListener("pointerleave", () => {
              border.style.background = "transparent";
            });
            host.append(border);
          }
          start = null;
        }
      }
    }
  }
}
