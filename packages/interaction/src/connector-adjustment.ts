import {
  connectorPathPoints,
  type Deck,
  type Frame,
  lineEndpoints,
  locateElement,
  type ShapeElement,
  type SlideElement,
  type SnapGuide,
  shapeGeometry,
  snapToGrid,
  transposeConnectorPath,
  visualBounds,
} from "@ptica/core/engine";
import { elementParentSpace, groupToSlide } from "./group-space.ts";
import type { ShapeHandle } from "./shape-adjustments.ts";

/** 黄色いハンドルは矩形でなく、動かす辺と平行な実線分へ寄せる。 */
export function snapConnectorAdjustment(
  deck: Deck,
  shape: ShapeElement,
  index: number,
  point: { x: number; y: number },
  tolerance: number,
  handle: ShapeHandle | undefined,
  grid?: number,
): { point: { x: number; y: number }; guides: SnapGuide[] } {
  const axis = handle?.controls[0]?.axis;
  if (!shapeGeometry(shape).startsWith("bentConnector") || (axis !== "x" && axis !== "y")) return { point, guides: [] };
  const f = shape.frame;
  const parentSpace = elementParentSpace(deck, shape.id);
  const rad = (f.rot * Math.PI) / 10800000;
  const toWorld = (p: { x: number; y: number }) => {
    const x = (p.x - f.cx / 2) * (f.flipH ? -1 : 1),
      y = (p.y - f.cy / 2) * (f.flipV ? -1 : 1);
    return parentSpace.toSlide({
      x: f.x + f.cx / 2 + x * Math.cos(rad) - y * Math.sin(rad),
      y: f.y + f.cy / 2 + x * Math.sin(rad) + y * Math.cos(rad),
    });
  };
  const toLocal = (world: { x: number; y: number }) => {
    const p = parentSpace.fromSlide(world);
    const x = p.x - f.x - f.cx / 2,
      y = p.y - f.y - f.cy / 2;
    return {
      x: f.cx / 2 + (x * Math.cos(rad) + y * Math.sin(rad)) * (f.flipH ? -1 : 1),
      y: f.cy / 2 + (-x * Math.sin(rad) + y * Math.cos(rad)) * (f.flipV ? -1 : 1),
    };
  };
  const loc = locateElement(deck, shape.id)!;
  const elements = deck.slides[loc.slideIndex]!.elements;
  const targets: number[] = [];
  const edges = (points: { x: number; y: number }[], own = false) => {
    const ps = points.map(toLocal);
    for (let i = 0; i < ps.length - 1; i++) {
      if (own && i === index + 1) continue;
      const a = ps[i]!,
        b = ps[i + 1]!;
      if (Math.abs(a[axis] - b[axis]) < 1e-6) targets.push(a[axis]);
    }
    if (own && ps.length) targets.push(ps[0]![axis], ps.at(-1)![axis]);
  };
  const visit = (el: SlideElement, parents: Frame[]) => {
    if (el.type === "group") {
      for (const child of el.children) visit(child, [...parents, el.frame]);
      // 自分を含む枠を吸着候補にしない。他のグループ全体への従来の吸着は残す。
      if (parentSpace.ancestorIds.has(el.id)) return;
    }
    const inSlide = (points: { x: number; y: number }[]) => points.map((p) => groupToSlide(parents, p));
    const path = el.type === "shape" ? connectorPathPoints(el.id === shape.id ? shape : el) : [];
    if (path.length) {
      edges(inSlide(path), el.id === shape.id);
      return;
    }
    if (el.id === shape.id) return;
    const b = visualBounds(el),
      x = b.x,
      y = b.y,
      w = b.cx,
      hh = b.cy;
    edges(
      inSlide([
        { x, y },
        { x: x + w, y },
        { x: x + w, y: y + hh },
        { x, y: y + hh },
        { x, y },
      ]),
    );
    edges(
      inSlide([
        { x: x + w / 2, y },
        { x: x + w / 2, y: y + hh },
      ]),
    );
    edges(
      inSlide([
        { x, y: y + hh / 2 },
        { x: x + w, y: y + hh / 2 },
      ]),
    );
  };
  for (const el of elements) visit(el, []);
  let best = point[axis],
    distance = tolerance + 1;
  for (const target of targets) {
    const d = Math.abs(target - point[axis]);
    if (d <= tolerance && d < distance) {
      best = target;
      distance = d;
    }
  }
  const local = { ...point, [axis]: best };
  const world = toWorld(local),
    origin = toWorld({ x: 0, y: 0 }),
    unit = toWorld({ x: axis === "x" ? 1 : 0, y: axis === "y" ? 1 : 0 });
  const worldAxis = Math.abs(unit.x - origin.x) > 1 - 1e-6 ? "x" : Math.abs(unit.y - origin.y) > 1 - 1e-6 ? "y" : undefined;
  if (distance <= tolerance)
    return { point: local, guides: worldAxis ? [{ axis: worldAxis, position: Math.round(world[worldAxis]) }] : [] };
  if (grid && worldAxis) {
    world[worldAxis] = snapToGrid(world[worldAxis], deck.slideSize[worldAxis === "x" ? "cx" : "cy"] / 2, grid);
    local[axis] = toLocal(world)[axis];
  }
  return { point: local, guides: [] };
}

/** 頂点の軸を入れ替える。整数EMUの丸めで端点が操作ごとに移動しない枠を選ぶ。 */
export function transposeConnectorShape(shape: ShapeElement): ShapeElement {
  if (shape.connectorPath) return transposeConnectorPath(shape);
  const f = shape.frame;
  const frame = {
    ...f,
    x: Math.round(f.x + (f.cx - f.cy) / 2),
    y: Math.round(f.y + (f.cy - f.cx) / 2),
    cx: f.cy,
    cy: f.cx,
    rot: (f.rot + 5400000) % 21600000,
    flipH: f.flipV,
    flipV: !f.flipH,
  };
  const ends = lineEndpoints(shape);
  let best = { ...shape, frame },
    distance = Infinity;
  for (const dx of [0, -1, 1])
    for (const dy of [0, -1, 1]) {
      const candidate = { ...shape, frame: { ...frame, x: frame.x + dx, y: frame.y + dy } };
      const next = lineEndpoints(candidate);
      const error = (["start", "end"] as const).reduce(
        (sum, side) => sum + (next[side].x - ends[side].x) ** 2 + (next[side].y - ends[side].y) ** 2,
        0,
      );
      if (error < distance) {
        best = candidate;
        distance = error;
      }
    }
  return best;
}
