import { createFrame, points as pt } from "@ptica/drawingml";
import type { LinePoint } from "./connectors.ts";
import type { Connection, ConnectorPath, Frame, SlideElement } from "./drawing-view.ts";
import { type Rect, visualBounds } from "./geometry.ts";

type Side = Connection["side"];
type Axis = "x" | "y";
const sides = ["right", "bottom", "left", "top"] as const;
const gap = pt(12); // 図形の外側を回るときの余白。

/** 直交経路の出入り方向。回転した接続辺の外向き法線を最も近い四方向に合わせる。 */
export function outwardSide(frame: Frame, side: Side): Side {
  let index = sides.indexOf(side);
  if (index % 2 === 0 ? frame.flipH : frame.flipV) index += 2;
  return sides[(index + Math.round(frame.rot / 5400000) + 4) % 4]!;
}

type Port = { element: SlideElement; side: Side };
const axisOf = (side: Side): Axis => (side === "right" || side === "left" ? "x" : "y");
const signOf = (side: Side) => (side === "right" || side === "bottom" ? 1 : -1);
const extent = (rect: Rect, axis: Axis) => rect[axis] + rect[axis === "x" ? "cx" : "cy"];

function tracks(axis: Axis, a: LinePoint, b: LinePoint, bounds: Rect[]) {
  const values = new Set([Math.round((a[axis] + b[axis]) / 2)]);
  if (bounds.length === 2) {
    const [first, last] = [...bounds].sort((u, v) => u[axis] - v[axis]);
    const near = extent(first!, axis),
      far = last![axis];
    if (near < far) {
      values.add(Math.round((near + far) / 2));
      // 1 EMUの隙間では整数の中点がない。どちらの辺からでも出入りできるよう両側を候補にする。
      if (far - near === 1) values.add(near);
    }
  }
  for (const rect of bounds) {
    values.add(rect[axis] - gap);
    values.add(extent(rect, axis) + gap);
  }
  values.add(Math.min(a[axis], b[axis]) - gap);
  values.add(Math.max(a[axis], b[axis]) + gap);
  return [...values];
}

/** 端点の図形の内部を通る長さ。図形が重なる場合も、通過が最も少ない経路を選べる。 */
function insideLength(a: LinePoint, b: LinePoint, axis: Axis, rect: Rect): number {
  const normal = axis === "x" ? "y" : "x";
  if (a[normal] <= rect[normal] || a[normal] >= extent(rect, normal)) return 0;
  return Math.max(0, Math.min(Math.max(a[axis], b[axis]), extent(rect, axis)) - Math.max(Math.min(a[axis], b[axis]), rect[axis]));
}

function routePoints(start: LinePoint, end: LinePoint, from?: Port, to?: Port): LinePoint[] {
  if (start.x === end.x && start.y === end.y) return [start, end];
  const first = from && outwardSide(from.element.frame, from.side);
  const last = to && outwardSide(to.element.frame, to.side);
  const bounds = [from, to].flatMap((port) => (port ? [visualBounds(port.element)] : []));
  const lanes = { x: tracks("x", start, end, bounds), y: tracks("y", start, end, bounds) };
  let best: LinePoint[] = [],
    overlap = Infinity,
    length = Infinity;
  const path = [start];
  // 2個の接続先の周囲では、互いに背を向けていても最大5辺で外側を回れる。
  // 最後の2辺の交点は一意。それより前の折れ点だけ、中央と図形の外側の候補を調べる。
  function visit(axis: Axis, remaining: number, cost: number, distance: number): void {
    const a = path.at(-1)!;
    const normal = axis === "x" ? "y" : "x";
    if (remaining === 1 && (a[normal] !== end[normal] || (last && axisOf(last) !== axis))) return;
    for (const pos of remaining <= 2 ? [end[axis]] : lanes[axis]) {
      const delta = pos - a[axis];
      if (!delta || (path.length === 1 && first && Math.sign(delta) !== signOf(first))) continue;
      if (remaining === 1 && last && Math.sign(delta) !== -signOf(last)) continue;
      const b = { ...a, [axis]: pos };
      const nextCost = bounds.reduce((sum, rect) => sum + insideLength(a, b, axis, rect), cost);
      if (nextCost > overlap) continue;
      const nextDistance = distance + Math.abs(delta);
      path.push(b);
      if (remaining > 1) visit(normal, remaining - 1, nextCost, nextDistance);
      else if (nextCost < overlap || path.length < best.length || (path.length === best.length && nextDistance < length)) {
        best = [...path];
        overlap = nextCost;
        length = nextDistance;
      }
      path.pop();
    }
  }
  for (let count = 1; count <= 5 && overlap > 0; count++) {
    for (const axis of ["x", "y"] as const) {
      if (!first || axisOf(first) === axis) visit(axis, count, 0, 0);
    }
  }
  return best;
}

export function autoConnectorRoute(
  start: LinePoint,
  end: LinePoint,
  from?: Port,
  to?: Port,
  curved = false,
): { frame: Frame; connectorPath: ConnectorPath } {
  const points = routePoints(start, end, from, to);
  // A curve with a free end is an S, whose bend a person can move. A quarter turn has none.
  if (curved && points.length === 3 && !(from && to)) {
    const [, corner] = points as [LinePoint, LinePoint, LinePoint];
    const axis: Axis = (corner.y === start.y) === !to ? "x" : "y";
    const middle = Math.round((start[axis] + end[axis]) / 2);
    points.splice(1, 1, { ...start, [axis]: middle }, { ...end, [axis]: middle });
  }
  const xs = points.map((p) => p.x),
    ys = points.map((p) => p.y);
  const x = Math.min(...xs),
    y = Math.min(...ys);
  const cx = Math.max(...xs) - x,
    cy = Math.max(...ys) - y;
  return {
    frame: createFrame(x, y, cx, cy),
    connectorPath: {
      axis: points[0]!.y === points[1]!.y ? "x" : "y",
      width: Math.max(1, cx),
      height: Math.max(1, cy),
      points: points.map((p) => ({ x: p.x - x, y: p.y - y })),
    },
  };
}
