import {
  cropImageEdge,
  type Deck,
  type Editor,
  lineEndpoints,
  locateElement,
  moveBy,
  moveLineEnd,
  type Operation,
  OperationError,
  type Proposal,
  panImageCrop,
  resizeGroup,
  resizeImage,
  resizeShape,
  resizeTable,
  resizeTableAxis,
  rotateElement,
  type SnapGuide,
} from "@ptica/core/app-api";
import {
  connectorLocalPoints,
  insertConnectorDetour,
  insertConnectorSegmentDetour,
  type ResizeDirection,
  resizeHandlePoint,
  shapeGeometry,
  snapMove,
  snapResize,
  snapToGrid,
  visualBounds,
} from "@ptica/core/engine";
import { snapConnectorAdjustment, transposeConnectorShape } from "./connector-adjustment.ts";
import { elementParentSpace } from "./group-space.ts";
import type { ShapeAdjustments } from "./shape-adjustments.ts";

export interface Point {
  x: number;
  y: number;
}
export interface DragOptions {
  adjustments?: ShapeAdjustments | undefined;
  editor: Editor;
  elementIds: string[];
  /** createHandlesのdata-handle。省略時は移動。 */
  handle?: string;
  /** スライド左上を原点としたpx座標。 */
  start: Point;
  emuPerPixel: number;
  threshold?: number;
  /** 移動・リサイズ中に6px以内の辺・中央へスナップする。 */
  snap?: boolean;
  /** グリッドの間隔（EMU）。他の要素への吸着がない軸を、グリッドへ寄せる。 */
  gridSpacing?: number;
}

/** プレビュー中は文書を変更せず、確定時だけEditorへ渡す。別の編集が入ったら中止する。 */
export class DragSession {
  readonly #options: DragOptions;
  readonly #version: number;
  readonly #deck: Deck;
  #closed = false;
  #proposal: Proposal | null = null;
  #transposeConnector: boolean | undefined;
  constructor(options: DragOptions) {
    if (
      !(options.emuPerPixel > 0) ||
      !Number.isFinite(options.emuPerPixel) ||
      !options.elementIds.length ||
      !finitePoint(options.start) ||
      !Number.isFinite(options.threshold ?? 3) ||
      (options.threshold ?? 3) < 0
    )
      throw new OperationError("invalid-drag", "Specify a target and positive coordinate scales.");
    if (
      options.handle !== undefined &&
      (!/^(rotate|pan|line:(start|end)|(?:shape|table):(nw|n|ne|e|se|s|sw|w)|(?:image|group):(nw|ne|sw|se)|crop:(left|right|top|bottom)|(?:row|column|adjust|segment):\d+)$/.test(
        options.handle,
      ) ||
        options.elementIds.length !== 1)
    )
      throw new OperationError("invalid-drag", "Specify a transform handle and a single target.");
    this.#options = { ...options, elementIds: [...options.elementIds], start: { ...options.start } };
    this.#version = options.editor.version;
    this.#deck = options.editor.drawingDeck();
  }
  /** constrain を true にすると、移動を移動量の大きい方の軸（左右か上下）に限る。折れ線の調整ハンドルでは迂回経路を追加する。 */
  preview(
    point: Point,
    snapping = true,
    constrain = false,
  ): { deck: Deck; moved: boolean; guides?: SnapGuide[]; track?: SnapGuide } | null {
    const { editor, start, emuPerPixel: scale, elementIds, handle } = this.#options;
    if (this.#closed || editor.version !== this.#version) {
      this.cancel();
      return null;
    }
    if (!finitePoint(point)) throw new OperationError("invalid-drag", "Coordinates must be finite numbers.");
    if (Math.hypot(point.x - start.x, point.y - start.y) < (this.#options.threshold ?? 3)) {
      this.#proposal = null;
      return { deck: editor.deck, moved: false };
    }
    const el = locateElement(this.#deck, elementIds[0]!)?.element;
    if (!el) throw new OperationError("not-found", "The drag target does not exist.");
    const f = el.frame,
      rad = ((-f.rot / 60000) * Math.PI) / 180;
    let x = (point.x - start.x) * scale,
      y = (point.y - start.y) * scale;
    const lock = !handle && constrain ? (Math.abs(x) >= Math.abs(y) ? "x" : "y") : undefined;
    if (lock === "x") y = 0;
    else if (lock === "y") x = 0;
    const [kind, index] = handle?.split(":") ?? [];
    const delta =
      kind === "adjust" || kind === "segment" || kind === "line"
        ? elementParentSpace(this.#deck, el.id).vectorFromSlide({ x, y })
        : { x, y };
    let dx = (delta.x * Math.cos(rad) - delta.y * Math.sin(rad)) * (f.flipH ? -1 : 1),
      dy = (delta.x * Math.sin(rad) + delta.y * Math.cos(rad)) * (f.flipV ? -1 : 1);
    let operations: Operation[];
    let guides: SnapGuide[] = [];
    let track: SnapGuide | undefined;
    const resizing = kind === "shape" || kind === "image" || kind === "group" || kind === "table";
    const grid = this.#options.snap && snapping ? this.#options.gridSpacing : undefined;
    const centerX = this.#deck.slideSize.cx / 2,
      centerY = this.#deck.slideSize.cy / 2;
    if (resizing && this.#options.snap && snapping) {
      const snapped = snapResize(this.#deck, el.id, index as ResizeDirection, dx, dy, 6 * scale);
      dx = snapped.dx;
      dy = snapped.dy;
      guides = snapped.guides;
      // 回転・反転のある枠はローカルの移動量と辺の座標が対応しないので、グリッドへ寄せない。
      if (grid && !f.rot && !f.flipH && !f.flipV) {
        const free = (axis: "x" | "y") => !guides.some((g) => g.axis === axis);
        const side = index as string;
        if (free("x") && side.includes("e")) dx = snapToGrid(f.x + f.cx + dx, centerX, grid) - f.x - f.cx;
        else if (free("x") && side.includes("w")) dx = snapToGrid(f.x + dx, centerX, grid) - f.x;
        if (free("y") && side.includes("s")) dy = snapToGrid(f.y + f.cy + dy, centerY, grid) - f.y - f.cy;
        else if (free("y") && side.includes("n")) dy = snapToGrid(f.y + dy, centerY, grid) - f.y;
      }
    }
    if (!handle) {
      const delta = this.#options.snap && snapping ? snapMove(this.#deck, elementIds, x, y, 6 * scale) : { dx: x, dy: y, guides: [] };
      if (grid) {
        const boxes = elementIds.map((id) => {
          const found = locateElement(this.#deck, id);
          if (!found) throw new OperationError("not-found", `Element not found: ${id}`);
          return visualBounds(found.element);
        });
        const left = Math.min(...boxes.map((b) => b.x)),
          top = Math.min(...boxes.map((b) => b.y));
        if (!delta.guides.some((g) => g.axis === "x")) delta.dx = snapToGrid(left + delta.dx, centerX, grid) - left;
        if (!delta.guides.some((g) => g.axis === "y")) delta.dy = snapToGrid(top + delta.dy, centerY, grid) - top;
      }
      // Do not snap along the locked axis; keep only snapping and guides for the moving axis.
      if (lock === "x") delta.dy = 0;
      else if (lock === "y") delta.dx = 0;
      operations = moveBy(this.#deck, elementIds, delta.dx, delta.dy);
      guides = lock ? delta.guides.filter((g) => g.axis === lock) : delta.guides;
      // Show the pre-move center track of the selection along the locked axis, matching PowerPoint.
      if (lock) {
        const boxes = elementIds.map((id) => {
          const found = locateElement(this.#deck, id);
          if (!found) throw new OperationError("not-found", `Element not found: ${id}`);
          return visualBounds(found.element);
        });
        const axis = lock === "x" ? "y" : "x",
          size = axis === "x" ? "cx" : "cy";
        const min = Math.min(...boxes.map((b) => b[axis])),
          max = Math.max(...boxes.map((b) => b[axis] + b[size]));
        track = { axis, position: Math.round((min + max) / 2) };
      }
    } else if (kind === "line" && el.type === "shape") {
      const endpoint = lineEndpoints(el)[index as "start" | "end"];
      operations = moveLineEnd(
        this.#deck,
        el.id,
        index as "start" | "end",
        { x: endpoint.x + delta.x, y: endpoint.y + delta.y },
        snapping ? 8 * scale : null,
      );
    } else if (el.type === "shape" && kind === "segment") {
      const segment = Number(index);
      const a = connectorLocalPoints(el)[segment];
      if (!a) throw new OperationError("invalid-drag", "The connector segment does not exist.");
      operations = insertConnectorSegmentDetour(el, segment, { x: a.x + dx, y: a.y + dy });
    } else if (el.type === "shape" && kind === "adjust") {
      const adjustments = this.#options.adjustments;
      const h = adjustments?.handles(el)[Number(index)];
      if (!h || !adjustments) throw new OperationError("invalid-drag", "The shape adjustment handle does not exist.");
      const axis = h.controls[0]?.axis;
      const bent = shapeGeometry(el).startsWith("bentConnector");
      if (bent && !constrain && this.#transposeConnector === undefined && Math.hypot(dx, dy) >= 8 * scale) {
        const normal = Math.abs(axis === "x" ? dx : dy);
        const parallel = Math.abs(axis === "x" ? dy : dx);
        // 最初の明確な操作方向を保持し、ドラッグ途中の小さな揺れで経路を反転させない。
        this.#transposeConnector = parallel > normal * 1.5;
      }
      const transpose = bent && !constrain && this.#transposeConnector === true;
      const shape = transpose ? transposeConnectorShape(el) : el;
      const position = transpose && !el.connectorPath ? { x: h.y + dy, y: h.x + dx } : { x: h.x + dx, y: h.y + dy };
      const adjusted =
        this.#options.snap && snapping
          ? snapConnectorAdjustment(this.#deck, shape, Number(index), position, 6 * scale, adjustments.handles(shape)[Number(index)], grid)
          : { point: position, guides: [] };
      guides = adjusted.guides;
      operations = [
        ...(transpose && !el.connectorPath ? [{ type: "setElementProps" as const, elementId: el.id, props: { frame: shape.frame } }] : []),
        ...(bent && constrain
          ? insertConnectorDetour(shape, Number(index), adjusted.point)
          : adjustments.move(shape, Number(index), adjusted.point)),
      ];
    } else if (kind === "rotate") {
      const cx = (f.x + f.cx / 2) / scale,
        cy = (f.y + f.cy / 2) / scale;
      const delta = (((Math.atan2(point.y - cy, point.x - cx) - Math.atan2(start.y - cy, start.x - cx)) * 180) / Math.PI) * 60000;
      operations = rotateElement(this.#deck, el.id, f.rot + delta);
    } else if (el.type === "table" && kind === "table") {
      const cx = Math.max(
        el.columns.map((c) => c.width).length,
        Math.round(f.cx + (index!.includes("w") ? -dx : index!.includes("e") ? dx : 0)),
      );
      const cy = Math.max(
        el.rows.map((r) => r.height).length,
        Math.round(f.cy + (index!.includes("n") ? -dy : index!.includes("s") ? dy : 0)),
      );
      operations = resizeTable(this.#deck, el.id, {
        x: index!.includes("w") ? f.x + f.cx - cx : f.x,
        y: index!.includes("n") ? f.y + f.cy - cy : f.y,
        cx,
        cy,
      });
    } else if (el.type === "table" && (kind === "row" || kind === "column")) {
      const values = kind === "row" ? el.rows.map((r) => r.height) : el.columns.map((c) => c.width);
      const axisIndex = index !== undefined && /^\d+$/.test(index) ? Number(index) : -1;
      const current = values[axisIndex];
      if (current === undefined) throw new OperationError("invalid-drag", "The table axis handle does not exist.");
      operations = resizeTableAxis(this.#deck, el.id, kind, axisIndex, Math.max(1, Math.round(current + (kind === "row" ? dy : dx))));
    } else if ((el.type === "shape" || el.type === "custom") && kind === "shape") operations = resizeShape(el, index!, dx, dy);
    else if (el.type === "group" && kind === "group")
      operations = resizeGroup(this.#deck, el.id, index as "nw" | "ne" | "sw" | "se", dx, dy);
    else if (el.type === "image" && kind === "image") operations = resizeImage(el, index as "nw" | "ne" | "sw" | "se", dx, dy);
    else if (el.type === "image" && kind === "pan") operations = panImageCrop(el, dx, dy);
    else if (el.type === "image" && kind === "crop")
      operations = cropImageEdge(el, index as keyof typeof el.crop, index === "left" || index === "right" ? dx : dy);
    else throw new OperationError("invalid-drag", "The handle does not belong to the target.");
    operations = editor.storeDrawingOperations(operations);
    let proposal = editor.propose({
      baseVersion: this.#version,
      operations,
      origin: "user",
      label: kind === "segment" ? "コネクタの迂回を追加" : kind === "adjust" ? "図形の形状変更" : handle ? "寸法・切り取りの変更" : "移動",
    });
    if (!proposal.preview || !proposal.operations)
      throw new OperationError("invalid-drag", proposal.errors.map((e) => e.message).join(" / "));
    if (kind === "table" && index!.includes("n")) {
      const resized = locateElement(proposal.preview, el.id)!.element;
      const y = f.y + f.cy - resized.frame.cy;
      if (resized.frame.y !== y)
        proposal = editor.propose({
          baseVersion: this.#version,
          operations: [...proposal.operations, { type: "setElementProps", elementId: el.id, props: { frame: { ...resized.frame, y } } }],
          origin: "user",
          label: "表のサイズ変更",
        });
    }
    if (!proposal.preview) throw new OperationError("invalid-drag", "Cannot compute the transform result.");
    if (resizing && guides.length) {
      const frame = locateElement(proposal.preview, el.id)!.element.frame;
      const point = resizeHandlePoint(frame, index as ResizeDirection);
      guides = guides.filter((g) => Math.abs(point[g.axis] - g.position) <= 1);
    }
    this.#proposal = proposal;
    return { deck: proposal.preview, moved: true, guides, ...(track ? { track } : {}) };
  }
  commit(point: Point, snapping = true, constrain = false): ReturnType<Editor["accept"]> | null {
    if (!this.preview(point, snapping, constrain)?.moved || !this.#proposal) {
      this.cancel();
      return null;
    }
    this.#closed = true;
    return this.#options.editor.accept(this.#proposal);
  }
  cancel(): void {
    this.#closed = true;
    this.#proposal = null;
  }
}

function finitePoint(point: Point): boolean {
  return Number.isFinite(point.x) && Number.isFinite(point.y);
}
