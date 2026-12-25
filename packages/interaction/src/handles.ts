import type { CustomElement, Frame } from "@ptica/core/app-api";
import type { GroupElement, ImageElement, ShapeElement, TableCell, TableElement } from "@ptica/core/drawing";
import {
  connectorLocalPoints,
  contentFrame,
  isCurvedConnector,
  isLineGeometry,
  isRoutedConnector,
  type ResizeDirection,
  supportsTransform,
} from "@ptica/core/engine";
import { type Corner, formatHandle, type HandleId } from "./handle-id.ts";
import { MARKS } from "./marks.ts";
import type { ShapeAdjustments, ShapeHandle, ShapeSegment } from "./shape-adjustments.ts";

/** A handle that resizes, crops or turns an element, or moves an end of a line. */
export type TransformHandle = Exclude<HandleId, { kind: "row" | "column" | "adjust" | "segment" | "pan" }>;

/** The names and tooltips of the handles, in the language of the UI that shows them. */
export interface HandleLabels {
  /** The name of a transform handle, which is also its tooltip. several is true for the frame around several elements. */
  handle(handle: TransformHandle, several?: boolean): string;
  /** The name of the adjustment handle at index of a shape, also its tooltip. */
  adjustment(index: number): string;
  /**
   * The name and the tooltip of a point of a freeform, of a control point that bends the curve at that point, or of the
   * line or curve that starts there. number counts the points on the outline from 1.
   */
  point(kind: "point" | "control" | "segment", number: number): { name: string; title: string };
  /** The tooltip of a handle that bends an elbow or a curve. That of an elbow also turns its route around. */
  connectorAdjustment(curved: boolean): string;
  /** The name of the handle on an end segment of a bent connector, also its tooltip. */
  readonly connectorSegment: string;
  /** The name and the tooltip of the border after the row or column at index, which resizes it. */
  tableBorder(axis: "row" | "column", index: number): { name: string; title: string };
  /** The tooltip of the outer edges of a table, which move it. */
  readonly moveTable: string;
  /** The name of the button under an empty text box that moves it, also its tooltip. */
  readonly moveTextBox: string;
}

/**
 * The size of one screen pixel in the pixels of the slide, which the overlay around the handles sets for the zoom. All
 * marks are measured in it, so that they keep their size on the screen without being drawn again.
 */
export const HANDLE_UNIT = "--cx-handle-unit";
const units = (n: number) => `calc(${n} * var(${HANDLE_UNIT}))`;
/** Sizes on the screen: what a handle shows, and the handle that turns an element. */
const MARK = 10,
  ROTATE_MARK = 16,
  MOVE_MARK = 24;
/** The area that a press can hit, on the screen. A finger needs a larger one, and what shows stays the same. */
const areaFor = (coarse = false) => (coarse ? 44 : 24);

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
] as const satisfies readonly (readonly [ResizeDirection, number, number])[];

/**
 * The resize handles that a frame of this size on the screen has room for. The corners always stay. The handle in the
 * middle of an edge goes when its area would cover those of the corners.
 */
export function fittingDirections(width: number, height: number, coarse = false): ReadonlySet<ResizeDirection> {
  const least = 2 * areaFor(coarse);
  return new Set(
    RESIZE_POINTS.filter(([, x, y]) => (x !== 0.5 || width >= least) && (y !== 0.5 || height >= least)).map(([direction]) => direction),
  );
}

/** Shows the handles that the frame has room for at the zoom. The other sizes follow HANDLE_UNIT. */
export function fitHandles(host: HTMLElement, zoom: number): void {
  const { width, height } = host.style;
  const fitting = fittingDirections(Number.parseFloat(width) * zoom, Number.parseFloat(height) * zoom, "coarse" in host.dataset);
  for (const node of host.querySelectorAll<HTMLElement>("[data-direction]"))
    node.hidden = !fitting.has(node.dataset.direction as ResizeDirection);
}

const CORNER_POINTS = RESIZE_POINTS.filter(([, x, y]) => x !== 0.5 && y !== 0.5);

const resizeCursor = (x: number, y: number) =>
  x === 0.5 ? "ns-resize" : y === 0.5 ? "ew-resize" : x === y ? "nwse-resize" : "nesw-resize";

interface Point {
  x: number;
  y: number;
}
type Styles = Partial<CSSStyleDeclaration>;

/** One handle: a transparent area to press, and in it a mark at a point of the slide. */
interface HandleShape {
  /** Without an id, a drag does not hold the handle. */
  id?: HandleId;
  label: string;
  cursor: string;
  /** The place of the mark in the local coordinates of the element, in slide pixels. */
  at: Point;
  /**
   * The way out of the element for each axis, -1, 0 or 1. The area reaches at most a third of `size` inward and the rest
   * outward, so that the middle of a small element can still be pressed.
   */
  out?: Point;
  /** Half of the area, as a CSS length. Half of that of the host when left out. */
  half?: string;
  mark?: Styles;
  size?: number;
  round?: boolean;
}

const center: Styles = { display: "grid", placeItems: "center" };

function icon(doc: Document, size: number, path: string, strokeWidth: string): SVGElement {
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  for (const [key, value] of Object.entries({
    viewBox: "0 0 24 24",
    fill: "none",
    stroke: "currentColor",
    "stroke-width": strokeWidth,
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "aria-hidden": "true",
  }))
    svg.setAttribute(key, value);
  Object.assign(svg.style, { width: units(size), height: units(size) });
  const line = doc.createElementNS(svg.namespaceURI, "path");
  line.setAttribute("d", path);
  svg.append(line);
  return svg as SVGElement;
}

/** The handles over one frame, in its local coordinates. */
class HandleHost {
  readonly node: HTMLElement;
  /** The size of the frame in slide pixels. */
  readonly width: number;
  readonly height: number;
  /** The area of a handle that a press can hit, on the screen. */
  readonly area: number;
  readonly #doc: Document;
  readonly #labels: HandleLabels;

  /** Without an element id, the handles belong to all selected elements. */
  constructor(
    doc: Document,
    frame: Frame,
    elementId: string | undefined,
    { scale, labels, coarse }: { scale: number; labels: HandleLabels; coarse?: boolean | undefined },
  ) {
    this.#doc = doc;
    this.#labels = labels;
    this.area = areaFor(coarse);
    this.width = frame.cx / scale;
    this.height = frame.cy / scale;
    this.node = doc.createElement("div");
    if (elementId !== undefined) this.node.dataset.elementId = elementId;
    this.node.className = "cx-handles";
    this.node.toggleAttribute("data-coarse", Boolean(coarse));
    Object.assign(this.node.style, {
      position: "absolute",
      left: `${frame.x / scale}px`,
      top: `${frame.y / scale}px`,
      width: `${this.width}px`,
      height: `${this.height}px`,
      transform: frameTransform(frame),
    });
  }

  add({ id, label, cursor, at, out = { x: 0, y: 0 }, half = units(this.area / 2), mark, size = MARK, round = false }: HandleShape) {
    const button = this.#doc.createElement("button");
    button.type = "button";
    // Tab goes from element to element, not through their handles.
    button.tabIndex = -1;
    button.setAttribute("aria-label", label);
    button.title = label;
    if (this.node.dataset.elementId !== undefined) button.dataset.elementId = this.node.dataset.elementId;
    if (id) button.dataset.handle = formatHandle(id);
    // How far the area reaches back from the point toward the start of the axis.
    const back = (toward: number, length: number) => {
      const inward = `min(${half}, ${length / 3}px)`;
      return toward === 0 ? half : toward < 0 ? `(2 * ${half} - ${inward})` : inward;
    };
    const left = back(out.x, this.width),
      top = back(out.y, this.height);
    Object.assign(button.style, {
      position: "absolute",
      pointerEvents: "auto",
      left: `calc(${at.x}px - ${left})`,
      top: `calc(${at.y}px - ${top})`,
      width: `calc(2 * ${half})`,
      height: `calc(2 * ${half})`,
      padding: "0",
      border: "0",
      background: "transparent",
      cursor,
    });
    const shown = this.#doc.createElement("span");
    shown.className = "cx-mark";
    Object.assign(shown.style, {
      position: "absolute",
      pointerEvents: "none",
      left: `calc(${left} - ${size / 2} * var(${HANDLE_UNIT}))`,
      top: `calc(${top} - ${size / 2} * var(${HANDLE_UNIT}))`,
      width: units(size),
      height: units(size),
      boxSizing: "border-box",
      border: `${units(2)} solid ${MARKS.accent}`,
      borderRadius: round ? "50%" : units(3),
      background: MARKS.halo,
      color: MARKS.accent,
      boxShadow: `0 0 0 ${units(1)} ${MARKS.halo}`,
      ...mark,
    } satisfies Styles);
    button.append(shown);
    this.node.append(button);
    return { button, mark: shown };
  }

  #name(handle: TransformHandle): string {
    return this.#labels.handle(handle, this.node.dataset.elementId === undefined);
  }

  /** The handles that resize the frame, from the edges and corners in `points`. */
  resize(points: readonly (typeof RESIZE_POINTS)[number][], id: (direction: ResizeDirection) => TransformHandle, round = false): void {
    for (const [direction, x, y] of points) {
      const { button } = this.add({
        id: id(direction),
        label: this.#name(id(direction)),
        cursor: resizeCursor(x, y),
        at: { x: x * this.width, y: y * this.height },
        out: { x: 2 * x - 1, y: 2 * y - 1 },
        round,
      });
      button.dataset.direction = direction;
    }
  }

  /**
   * Draws the segments of a freeform, which a person can press anywhere, and lines from points to others, in EMU and in
   * slide pixels. name tells the name and the tooltip of a segment.
   */
  outline(
    segments: readonly string[],
    stems: readonly (readonly [Point, Point])[],
    scale: number,
    name: (index: number) => { name: string; title: string },
  ): void {
    const node = (tag: string, attributes: Record<string, string>, styles: Styles = {}) => {
      const made = this.#doc.createElementNS("http://www.w3.org/2000/svg", tag);
      for (const [key, value] of Object.entries(attributes)) made.setAttribute(key, value);
      Object.assign((made as SVGElement).style, styles);
      return made as SVGElement;
    };
    const svg = node(
      "svg",
      { width: "1", height: "1" },
      { position: "absolute", left: "0", top: "0", overflow: "visible", pointerEvents: "none" },
    );
    const line = (d: string, width: number, stroke: string) =>
      node("path", { d }, { fill: "none", stroke, strokeWidth: `calc(${width * scale} * var(${HANDLE_UNIT}))`, strokeLinecap: "round" });
    const paths = node("g", { transform: `scale(${1 / scale})` });
    const at = ({ x, y }: Point) => `${x * scale} ${y * scale}`;
    const joints = stems.map(([from, to]) => `M ${at(from)} L ${at(to)}`).join(" ");
    for (const d of [segments.join(" "), joints]) if (d) paths.append(line(d, 3, MARKS.halo), line(d, 1, MARKS.accent));
    segments.forEach((d, index) => {
      const hit = line(d, this.area / 2, "transparent");
      Object.assign(hit.style, { pointerEvents: "stroke", cursor: "pointer" });
      hit.dataset.handle = formatHandle({ kind: "segment", index });
      hit.dataset.elementId = this.node.dataset.elementId;
      const title = node("title", {});
      title.textContent = name(index).title;
      hit.append(title);
      paths.append(hit);
    });
    svg.append(paths);
    this.node.append(svg);
  }

  /** The handle above the frame that turns it, on a stem from the top edge. */
  rotate(): void {
    // Its area ends where that of the handle in the middle of the top edge starts, and the mark is at that end.
    const distance = (this.area + ROTATE_MARK) / 2;
    const stem = this.#doc.createElement("div");
    stem.className = "cx-rotate-stem";
    Object.assign(stem.style, {
      position: "absolute",
      pointerEvents: "none",
      left: `calc(${this.width / 2}px - ${units(0.5)})`,
      top: units(ROTATE_MARK / 2 - distance),
      width: units(1),
      height: units(distance - ROTATE_MARK / 2),
      background: MARKS.accent,
      boxShadow: `0 0 0 ${units(1)} ${MARKS.halo}`,
    } satisfies Styles);
    this.node.prepend(stem);
    const { button, mark } = this.add({
      id: { kind: "rotate" },
      label: this.#name({ kind: "rotate" }),
      cursor: "grab",
      at: { x: this.width / 2, y: 0 },
      size: ROTATE_MARK,
      round: true,
      mark: center,
    });
    button.style.top = units(-this.area * 1.5);
    mark.style.top = units(this.area * 1.5 - distance - ROTATE_MARK / 2);
    mark.append(icon(this.#doc, 10, "M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7", "2.6"));
  }
}

/**
 * Places the handles that change several elements as one on the frame around them: the corners, which keep the ratio, and
 * the handle that turns them, unless one of them cannot turn.
 */
export function createSelectionHandles(
  doc: Document,
  frame: Frame,
  options: { scale: number; zoom?: number; turns: boolean; labels: HandleLabels; coarse?: boolean },
): HTMLElement {
  const host = new HandleHost(doc, frame, undefined, options);
  host.resize(CORNER_POINTS, (direction) => ({ kind: "group", direction: direction as Corner }));
  if (options.turns) host.rotate();
  fitHandles(host.node, options.zoom ?? 1);
  return host.node;
}

/** How a frame is turned and flipped where it is drawn, about its center. */
export function frameTransform(frame: Pick<Frame, "rot" | "flipH" | "flipV">): string {
  return `rotate(${frame.rot / 60000}deg) scale(${frame.flipH ? -1 : 1}, ${frame.flipV ? -1 : 1})`;
}

/**
 * Places the handles of an element with its frame on the slide in its local coordinates, turned and flipped as it is
 * drawn. scale is EMU per CSS px. mode chooses the image's crop handles or the shape's vertex handles in place of the
 * ordinary ones. The element around the handles sets HANDLE_UNIT.
 */
export function createHandles(
  doc: Document,
  element: ImageElement | TableElement | ShapeElement | GroupElement | CustomElement,
  options: {
    scale: number;
    zoom?: number;
    mode?: "normal" | "crop" | "vertices";
    /** The point or segment of a freeform that the person works on. */
    chosen?: PointHandle | null;
    adjustments?: ShapeAdjustments | undefined;
    labels: HandleLabels;
    /** Whether fingers press the handles, which need larger areas. */
    coarse?: boolean;
  },
): HTMLElement {
  const { scale, zoom = 1, mode = "normal", adjustments, labels, coarse = false } = options;
  const crop = mode === "crop";
  const host = new HandleHost(doc, contentFrame(element), element.id, options);
  const { width, height } = host;
  const line = element.type === "shape" && isLineGeometry(element.geometry);
  /** The marks so far, in slide pixels. The area of a handle inside a shape ends halfway to the nearest of them. */
  const taken: Point[] = [];
  if (element.type === "table") {
    appendTableBorders(host.node, element, scale, labels, coarse);
    // The bands that select rows and columns are over the other two edges.
    const free = units(coarse ? host.area : TABLE_EDGE);
    for (const [edge, styles] of [
      ["top", { left: "0", bottom: "100%", width: "100%", height: units(TABLE_EDGE) }],
      ["bottom", { left: "0", top: "100%", width: "100%", height: free }],
      ["left", { right: "100%", top: "0", width: units(TABLE_EDGE), height: "100%" }],
      ["right", { left: "100%", top: "0", width: free, height: "100%" }],
    ] as const) {
      const border = doc.createElement("div");
      border.dataset.tableMove = element.id;
      border.dataset.tableEdge = edge;
      border.title = labels.moveTable;
      Object.assign(border.style, { position: "absolute", pointerEvents: "auto", cursor: "move", ...styles });
      host.node.append(border);
    }
    host.resize(RESIZE_POINTS, (direction) => ({ kind: "table", direction }), true);
  } else if (line) {
    const path = element.connectorPath ? connectorLocalPoints(element) : undefined;
    const inverse = element.geometry === "lineInv";
    const start = path ? { x: path[0]!.x / scale, y: path[0]!.y / scale } : { x: 0, y: inverse ? height : 0 },
      end = path ? { x: path.at(-1)!.x / scale, y: path.at(-1)!.y / scale } : { x: width, y: inverse ? 0 : height };
    const flat = Math.abs(end.x - start.x) >= Math.abs(end.y - start.y);
    for (const [name, at, other] of [
      ["start", start, end],
      ["end", end, start],
    ] as const) {
      const connected = Boolean(element.connections?.[name]);
      const { button } = host.add({
        id: { kind: "line", end: name },
        label: labels.handle({ kind: "line", end: name }),
        cursor: "move",
        at,
        out: flat ? { x: Math.sign(at.x - other.x), y: 0 } : { x: 0, y: Math.sign(at.y - other.y) },
        round: true,
        mark: connected ? { background: MARKS.accent } : {},
      });
      if (connected) button.dataset.connected = "true";
      taken.push(at);
    }
  } else if (crop) {
    // The handles that crop are filled, to tell them from the ones that resize the same image.
    const mark = { background: MARKS.accent };
    for (const [edge, x, y] of [
      ["left", 0, 0.5],
      ["right", 1, 0.5],
      ["top", 0.5, 0],
      ["bottom", 0.5, 1],
    ] as const)
      host.add({
        id: { kind: "crop", edge },
        label: labels.handle({ kind: "crop", edge }),
        cursor: resizeCursor(x, y),
        at: { x: x * width, y: y * height },
        out: { x: 2 * x - 1, y: 2 * y - 1 },
        mark,
      });
  } else if (mode === "vertices") {
    // The handles that resize the shape would cover the points at its edges.
  } else if (element.type === "shape" || element.type === "custom") {
    host.resize(RESIZE_POINTS, (direction) => ({ kind: "shape", direction }));
    for (const [, x, y] of RESIZE_POINTS) taken.push({ x: x * width, y: y * height });
  } else
    host.resize(CORNER_POINTS, (direction) => ({ kind: element.type === "group" ? "group" : "image", direction: direction as Corner }));
  if (supportsTransform(element) && !line && mode === "normal") host.rotate();
  if (element.type === "shape") {
    if (isEmptyTextBox(element)) {
      const { button, mark } = host.add({
        label: labels.moveTextBox,
        cursor: "move",
        at: { x: width / 2, y: height },
        size: MOVE_MARK,
        round: true,
        mark: { ...center, top: "0" },
      });
      button.dataset.elementMove = element.id;
      // Below the area of the handle in the middle of the bottom edge.
      button.style.top = `calc(${height}px + ${units(host.area + 2)} - min(${units(host.area / 2)}, ${height / 3}px))`;
      mark.append(icon(doc, 16, "M12 3v18M3 12h18M9 6l3-3 3 3M9 18l3 3 3-3M6 9l-3 3 3 3M18 9l3 3-3 3", "2"));
    }
    const curved = isCurvedConnector(element),
      bent = isRoutedConnector(element) && !curved;
    const points = bent ? connectorLocalPoints(element) : [];
    // An inner segment has an adjustment handle. The end segments get one too, which adds a detour. A curve has the
    // bends of its preset and no others.
    const segments = [...new Set(bent ? [0, points.length - 2] : [])].flatMap((index) => {
      const a = points[index]!,
        b = points[index + 1]!;
      return a.x === b.x && a.y === b.y ? [] : [{ index, x: (a.x + b.x) / (2 * scale), y: (a.y + b.y) / (2 * scale) }];
    });
    const handles = (adjustments?.handles(element) ?? []).map((h) => ({ ...h, x: h.x / scale, y: h.y / scale }));
    const adjusts = handles.filter((h) => h.kind !== "vertex");
    taken.push(...segments, ...adjusts);
    const half = (at: Point) => halfTo(at, taken, MARK / 2, host.area / 2);
    for (const at of segments) {
      const { button } = host.add({
        id: { kind: "segment", index: at.index },
        label: labels.connectorSegment,
        cursor: "move",
        at,
        half: half(at),
        round: true,
      });
      button.dataset.connectorRoute = "";
    }
    for (const at of adjusts) {
      const { button } = host.add({
        id: { kind: "adjust", index: at.index },
        label: labels.adjustment(at.index),
        cursor: "move",
        at,
        half: half(at),
        round: true,
        mark: { background: MARKS.adjust, border: `${units(1)} solid ${MARKS.adjustEdge}` },
      });
      if (bent || curved) {
        button.dataset.connectorRoute = "";
        button.title = labels.connectorAdjustment(curved);
      }
    }
    if (mode === "vertices")
      pointHandles(
        host,
        handles.filter((h) => h.kind === "vertex"),
        adjustments?.points?.segments(element) ?? [],
        { scale, labels, chosen: options.chosen, coarse },
      );
  }
  fitHandles(host.node, zoom);
  return host.node;
}

/** Half of the area of a handle, which ends halfway to the nearest mark, between two sizes on the screen. */
function halfTo(at: Point, marks: readonly Point[], least: number, most: number): string {
  const near = Math.min(...marks.map((p) => Math.max(Math.abs(p.x - at.x), Math.abs(p.y - at.y))).filter((d) => d > 0));
  return `clamp(${units(least)}, ${Math.min(near / 2, 1e6)}px, ${units(most)})`;
}

/** The point or the segment of a freeform that a person works on, by the index of its handle. */
export interface PointHandle {
  readonly kind: "adjust" | "segment";
  readonly index: number;
}

/**
 * The points of a freeform on its outline, and a smaller mark in the middle of each line and curve between them. The
 * control points show only for the point or the curve that the person works on, with a line to the point they belong to.
 */
function pointHandles(
  host: HandleHost,
  points: readonly ShapeHandle[],
  segments: readonly ShapeSegment[],
  { scale, labels, chosen, coarse }: { scale: number; labels: HandleLabels; chosen: PointHandle | null | undefined; coarse: boolean },
): void {
  const anchors = points.filter((point) => !point.anchors);
  const numbers = new Map(anchors.map((point, i) => [point.index, i + 1]));
  const own = chosen && points.find((point) => chosen.kind === "adjust" && point.index === chosen.index);
  const near = new Set(chosen?.kind === "segment" ? segments[chosen.index]?.ends : (own?.anchors ?? (own && [own.index])));
  const controls = points.filter(({ anchors }) => anchors && (!anchors.length || anchors.some((anchor) => near.has(anchor))));
  const isChosen = (kind: PointHandle["kind"], index: number) => chosen?.kind === kind && chosen.index === index;
  const byIndex = new Map(points.map((point) => [point.index, point]));
  host.outline(
    segments.map(({ d }) => d),
    controls.flatMap((control) => control.anchors!.map((anchor) => [byIndex.get(anchor)!, control] as const)),
    scale,
    (index) => labels.point("segment", numbers.get(segments[index]!.ends[0]!) ?? index + 1),
  );
  const marked = (button: HTMLElement, mark: HTMLElement, title: string, kind: PointHandle["kind"], index: number) => {
    button.title = title;
    if (!isChosen(kind, index)) return;
    button.dataset.chosen = "";
    mark.style.boxShadow = `0 0 0 ${units(1)} ${MARKS.halo}, 0 0 0 ${units(3)} ${MARKS.accent}`;
  };
  const middles = segments.map(({ x, y }) => ({ x: x / scale, y: y / scale }));
  const half = (at: Point) => (coarse ? halfTo(at, [...anchors, ...controls, ...middles], 8, host.area / 2) : units(8));
  // In the order of the outline, which is that of the Tab key. A point lies over the mark of a short line.
  const segment = ({ index, x, y, ends }: ShapeSegment) => {
    const { name, title } = labels.point("segment", numbers.get(ends[0]!) ?? index + 1);
    const { button, mark } = host.add({
      id: { kind: "segment", index },
      label: name,
      cursor: "pointer",
      at: { x: x / scale, y: y / scale },
      half: half({ x: x / scale, y: y / scale }),
      size: 8,
      round: true,
      mark: { border: `${units(1.5)} solid ${MARKS.adjustEdge}` },
    });
    marked(button, mark, title, "segment", index);
  };
  const vertex = (point: ShapeHandle) => {
    const control = point.anchors;
    const { name, title } = labels.point(control ? "control" : "point", numbers.get(control ? control[0]! : point.index) ?? 1);
    const { button, mark } = host.add({
      id: { kind: "adjust", index: point.index },
      label: name,
      cursor: "move",
      at: point,
      half: half(point),
      size: control ? 8 : MARK,
      round: !control,
      mark: control
        ? { border: `${units(1.5)} solid ${MARKS.accent}`, borderRadius: units(1) }
        : { background: MARKS.adjust, border: `${units(1)} solid ${MARKS.adjustEdge}` },
    });
    button.style.zIndex = "1";
    marked(button, mark, title, "adjust", point.index);
  };
  const marks = [
    ...segments.map((of) => ({ place: (of.ends[0] ?? 0) + 0.5, draw: () => segment(of) })),
    ...[...anchors, ...controls].map((point) => ({ place: point.index, draw: () => vertex(point) })),
  ];
  for (const { draw } of marks.sort((a, b) => a.place - b.place)) draw();
}

/** Whether an element is a text box without text, which has nothing to press but its frame. */
function isEmptyTextBox(element: ShapeElement): boolean {
  return (
    Boolean(element.textBox) &&
    !element.placeholder &&
    !element.pageNumber &&
    element.text?.paragraphs.length === 1 &&
    element.text.paragraphs[0]!.inlines.every((i) => i.type === "text" && !i.text)
  );
}

/** The width of what a press can hit at the edges and between the cells of a table, on the screen. */
const TABLE_EDGE = 6;

/** Makes the borders between cells draggable whatever their format, except where merged cells have none. */
function appendTableBorders(host: HTMLElement, table: TableElement, scale: number, labels: HandleLabels, coarse: boolean): void {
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
      const at = across[index + 1]!;
      // For fingers the border reaches into the cells, which keep the half in their middle.
      const reach = (size: number) =>
        coarse ? `clamp(${units(TABLE_EDGE / 2)}, ${size / 4}px, ${units(areaFor(coarse) / 2)})` : units(TABLE_EDGE / 2);
      const before = coarse || !last ? reach(at - across[index]!) : units(TABLE_EDGE);
      // A press outside the table moves it, so the last border is inside.
      const after = last ? "0px" : reach(across[index + 2]! - at);
      const near = `calc(${at}px - ${before})`,
        thickness = `calc(${before} + ${after})`;
      let start: number | null = null;
      for (let segment = 0; segment < along.length; segment++) {
        const a = segment < along.length - 1 ? (vertical ? grid[segment]![index]! : grid[index]![segment]!) : undefined;
        const b = !last && segment < along.length - 1 ? (vertical ? grid[segment]![index + 1]! : grid[index + 1]![segment]!) : undefined;
        const boundary = a && (last || (b && a !== b));
        if (boundary && start === null) start = segment;
        if (!boundary && start !== null) {
          // The outer edges and the handles there win, so a border between cells keeps away from its ends.
          const from = `calc(${along[start]!}px + ${units(4)})`,
            length = `max(0px, ${along[segment]! - along[start]!}px - ${units(8)})`;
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
            left: vertical ? near : from,
            top: vertical ? from : near,
            width: vertical ? thickness : length,
            height: vertical ? length : thickness,
          });
          border.addEventListener("pointerenter", () => {
            border.style.background = `${MARKS.accent}33`;
          });
          border.addEventListener("pointerleave", () => {
            border.style.background = "transparent";
          });
          host.append(border);
          start = null;
        }
      }
    }
  }
}
