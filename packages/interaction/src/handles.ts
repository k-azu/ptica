import type { CustomElement } from "@ptica/core/app-api";
import type { GroupElement, ImageElement, ShapeElement, TableCell, TableElement } from "@ptica/core/drawing";
import { connectorLocalPoints, isLineGeometry, shapeGeometry, supportsTransform } from "@ptica/core/engine";
import { formatHandle, type HandleId } from "./handle-id.ts";
import type { ShapeAdjustments } from "./shape-adjustments.ts";

/**
 * Places the handles of an element in its local coordinates, turned and flipped as it is drawn. scale is EMU per CSS
 * px. mode chooses the image's crop handles or the shape's vertex handles in place of the ordinary ones.
 */
export function createHandles(
  doc: Document,
  element: ImageElement | TableElement | ShapeElement | GroupElement | CustomElement,
  options: { scale: number; zoom?: number; mode?: "normal" | "crop" | "vertices"; adjustments?: ShapeAdjustments | undefined },
): HTMLElement {
  const { scale, zoom = 1, mode = "normal", adjustments } = options;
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
  const handle = (id: HandleId | undefined, label: string, x: number, y: number, cursor: string, width = 12, height = 12) => {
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
      border: "1px solid #2b6cd4",
      background: crop ? "#222" : "#fff",
      cursor,
    });
    host.append(node);
  };
  if (element.type === "table") {
    appendTableBorders(host, element, scale);
    const width = f.cx / scale,
      height = f.cy / scale;
    for (const [edge, left, top, w, h] of [
      ["上", 0, -6, width, 6],
      ["下", 0, height, width, 6],
      ["左", -6, 0, 6, height],
      ["右", width, 0, 6, height],
    ] as const) {
      const border = doc.createElement("div");
      border.dataset.tableMove = element.id;
      border.dataset.tableEdge = edge;
      border.title = "外枠をドラッグして表を移動";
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
    for (const [direction, label, x, y] of [
      ["nw", "左上", 0, 0],
      ["n", "上中央", 0.5, 0],
      ["ne", "右上", 1, 0],
      ["w", "左中央", 0, 0.5],
      ["e", "右中央", 1, 0.5],
      ["sw", "左下", 0, 1],
      ["s", "下中央", 0.5, 1],
      ["se", "右下", 1, 1],
    ] as const) {
      handle(
        { kind: "table", direction },
        `表の${label}を拡大縮小`,
        x * width,
        y * height,
        x === 0.5 ? "ns-resize" : y === 0.5 ? "ew-resize" : x === y ? "nwse-resize" : "nesw-resize",
      );
      (host.lastElementChild as HTMLElement).style.borderRadius = "50%";
    }
  } else if (element.type === "shape" && isLineGeometry(element.geometry)) {
    const inverse = element.geometry === "lineInv";
    const path = element.connectorPath ? connectorLocalPoints(element) : undefined;
    for (const end of ["start", "end"] as const) {
      handle(
        { kind: "line", end },
        end === "start" ? "線の始点" : "線の終点",
        path ? (end === "start" ? path[0]! : path.at(-1)!).x / scale : end === "start" ? 0 : f.cx / scale,
        path ? (end === "start" ? path[0]! : path.at(-1)!).y / scale : (end === "start") === inverse ? f.cy / scale : 0,
        "move",
      );
      const node = host.lastElementChild as HTMLElement;
      node.style.borderRadius = "50%";
      if (element.connections?.[end]) {
        node.dataset.connected = "true";
        node.style.background = "#d94b64";
      }
    }
  } else if (element.type === "shape" || element.type === "custom") {
    for (const [direction, x, y] of [
      ["nw", 0, 0],
      ["n", 0.5, 0],
      ["ne", 1, 0],
      ["w", 0, 0.5],
      ["e", 1, 0.5],
      ["sw", 0, 1],
      ["s", 0.5, 1],
      ["se", 1, 1],
    ] as const)
      handle(
        { kind: "shape", direction },
        `図形の${direction}を拡大縮小`,
        (x * f.cx) / scale,
        (y * f.cy) / scale,
        x === 0.5 ? "ns-resize" : y === 0.5 ? "ew-resize" : x === y ? "nwse-resize" : "nesw-resize",
      );
  } else if (crop) {
    handle({ kind: "pan" }, "切り取り内の画像を移動", f.cx / scale / 2, f.cy / scale / 2, "move", 28, 28);
    for (const [edge, x, y] of [
      ["left", 0, 0.5],
      ["right", 1, 0.5],
      ["top", 0.5, 0],
      ["bottom", 0.5, 1],
    ] as const)
      handle(
        { kind: "crop", edge },
        `画像の${{ left: "左", right: "右", top: "上", bottom: "下" }[edge]}を切り取り`,
        (x * f.cx) / scale,
        (y * f.cy) / scale,
        x === 0.5 ? "ns-resize" : "ew-resize",
      );
  } else
    for (const [corner, x, y] of [
      ["nw", 0, 0],
      ["ne", 1, 0],
      ["sw", 0, 1],
      ["se", 1, 1],
    ] as const)
      handle(
        { kind: element.type === "group" ? "group" : "image", direction: corner },
        `${element.type === "group" ? "グループ" : "画像"}の${{ nw: "左上", ne: "右上", sw: "左下", se: "右下" }[corner]}を拡大縮小`,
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
      background: "#2b6cd4",
    });
    host.append(stem);
    handle({ kind: "rotate" }, "要素を回転", f.cx / scale / 2, -distance, "grab", size, size);
    const node = host.lastElementChild as HTMLButtonElement;
    Object.assign(node.style, { borderRadius: "50%", display: "grid", placeItems: "center", color: "#2b6cd4" });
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
      handle(undefined, "テキストボックスを移動", f.cx / scale / 2, f.cy / scale + Math.max(28 / zoom, 6 + 16 / zoom), "move", size, size);
      const node = host.lastElementChild as HTMLButtonElement;
      node.dataset.elementMove = element.id;
      Object.assign(node.style, {
        borderRadius: "50%",
        boxSizing: "border-box",
        display: "grid",
        placeItems: "center",
        color: "#2b6cd4",
        left: "calc(50% - 12 * var(--cx-handle-unit))",
        top: "calc(100% + max(16 * var(--cx-handle-unit), 6px + 4 * var(--cx-handle-unit)))",
        width: "calc(24 * var(--cx-handle-unit))",
        height: "calc(24 * var(--cx-handle-unit))",
        borderWidth: "var(--cx-handle-unit)",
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
        handle(
          { kind: "segment", index: segment },
          "ドラッグで迂回を追加・ダブルクリックで経路を初期化",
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
      handle(
        { kind: "adjust", index: h.index },
        `${h.kind === "vertex" ? "頂点・制御点" : "図形の調整"} ${h.index + 1}`,
        h.x / scale,
        h.y / scale,
        "move",
      );
      const node = host.lastElementChild as HTMLButtonElement;
      if (shapeGeometry(element).startsWith("bentConnector")) {
        node.dataset.connectorRoute = "";
        node.title = "ドラッグで辺を移動・向きを変更。Shift+ドラッグで迂回を追加。ダブルクリックで経路を初期化";
      }
      node.style.background = "#ffd43b";
      node.style.border = "1px solid #8f6b00";
      node.style.transform = "rotate(45deg)";
      node.style.borderRadius = "1px";
    }
  }
  return host;
}

/** 罫線の書式によらずセル境界を操作できるようにし、結合で消えた境界だけを除く。 */
function appendTableBorders(host: HTMLElement, table: TableElement, scale: number): void {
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
            const label = `${index + 1}${vertical ? "列" : "行"}目の${vertical ? "右" : "下"}境界`;
            border.title = `${label}をドラッグして${vertical ? "列幅" : "行高"}を変更`;
            border.setAttribute("aria-label", label);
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
              border.style.background = "#2b6cd433";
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
