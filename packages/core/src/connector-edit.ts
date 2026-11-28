import { OperationError } from "./apply.ts";
import { connectorFramePoint, connectorLocalPoints } from "./connector-path.ts";
import type { LinePoint } from "./connectors.ts";
import type { Operation } from "./drawing-operations.ts";
import type { ConnectorPath, ShapeElement } from "./drawing-view.ts";
import { shapeGeometry } from "./preset-geometry.ts";

export function connectorAxis(shape: ShapeElement): "x" | "y" {
  return shape.connectorPath?.axis ?? "x";
}
export function connectorBendAxis(shape: ShapeElement, index: number): "x" | "y" {
  return index % 2 === 0 ? connectorAxis(shape) : connectorAxis(shape) === "x" ? "y" : "x";
}
/** 現在の枠のローカル座標で経路を設定し、端点の位置を保って枠を取り直す。 */
export function connectorPathProps(
  shape: ShapeElement,
  input: readonly LinePoint[],
  axis = connectorAxis(shape),
): { frame: ShapeElement["frame"]; connectorPath: ConnectorPath } {
  if (
    input.length < (shape.routing === "auto" ? 2 : 4) ||
    input.length > 64 ||
    input.some((p) => !Number.isFinite(p.x) || !Number.isFinite(p.y))
  )
    throw new OperationError("invalid-connector-path", "Check the number and coordinates of polyline vertices.");
  const points = input.map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) }));
  const left = Math.min(...points.map((p) => p.x)),
    top = Math.min(...points.map((p) => p.y));
  const width = Math.max(...points.map((p) => p.x)) - left,
    height = Math.max(...points.map((p) => p.y)) - top;
  const center = connectorFramePoint(shape.frame, { x: left + width / 2, y: top + height / 2 });
  const path: ConnectorPath = {
    axis,
    width: Math.max(1, width),
    height: Math.max(1, height),
    points: points.map((p) => ({ x: p.x - left, y: p.y - top })),
  };
  const frame = { ...shape.frame, x: Math.round(center.x - width / 2), y: Math.round(center.y - height / 2), cx: width, cy: height };
  const ends = [points[0]!, points.at(-1)!]
    .map((p) => connectorFramePoint(shape.frame, p))
    .map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) }));
  let best = frame,
    distance = Infinity;
  for (const dx of [0, -1, 1])
    for (const dy of [0, -1, 1]) {
      const candidate = { ...frame, x: frame.x + dx, y: frame.y + dy };
      const next = [path.points[0]!, path.points.at(-1)!].map((p) => connectorFramePoint(candidate, p));
      const error = next.reduce((sum, p, i) => sum + (Math.round(p.x) - ends[i]!.x) ** 2 + (Math.round(p.y) - ends[i]!.y) ** 2, 0);
      if (error < distance) {
        best = candidate;
        distance = error;
      }
    }
  return { frame: best, connectorPath: path };
}
function check(shape: ShapeElement, index: number, point: LinePoint): LinePoint[] {
  const points = connectorLocalPoints(shape);
  if (
    !shapeGeometry(shape).startsWith("bentConnector") ||
    !Number.isInteger(index) ||
    index < 0 ||
    index >= points.length - 3 ||
    !Number.isFinite(point.x) ||
    !Number.isFinite(point.y)
  )
    throw new OperationError("invalid-adjustment", "Specify a polyline adjustment handle and finite coordinates.");
  return points;
}
export function moveConnectorBend(shape: ShapeElement, index: number, point: LinePoint): Operation[] {
  const points = check(shape, index, point),
    axis = connectorBendAxis(shape, index);
  points[index + 1]![axis] = point[axis];
  points[index + 2]![axis] = point[axis];
  return [
    {
      type: "setElementProps",
      elementId: shape.id,
      props: { ...connectorPathProps(shape, points), ...(shape.routing === "auto" && { routing: "elbow" }) },
    },
  ];
}
/** 指定した途中の辺に4つの折れ点を挿入する。端点と元の辺の両端は動かさない。 */
export function insertConnectorDetour(shape: ShapeElement, index: number, point: LinePoint): Operation[] {
  check(shape, index, point);
  return insertConnectorSegmentDetour(shape, index + 1, point);
}

/** 始端・終端を含む辺に、両端を固定したまま直角の迂回を作る。 */
export function insertConnectorSegmentDetour(shape: ShapeElement, segment: number, point: LinePoint): Operation[] {
  const points = connectorLocalPoints(shape);
  if (
    !shapeGeometry(shape).startsWith("bentConnector") ||
    !Number.isInteger(segment) ||
    segment < 0 ||
    segment >= points.length - 1 ||
    !Number.isFinite(point.x) ||
    !Number.isFinite(point.y)
  )
    throw new OperationError("invalid-adjustment", "Specify a polyline segment and finite coordinates.");
  const tangent = connectorBendAxis(shape, segment),
    normal = tangent === "x" ? "y" : "x";
  if (points.length > 60) throw new OperationError("invalid-adjustment", "A polyline supports at most 64 vertices.");
  const a = points[segment]!,
    b = points[segment + 1]!;
  if (Math.round(point[normal]) === Math.round(a[normal])) return [];
  const span = b[tangent] - a[tangent];
  const first = { ...a, [tangent]: a[tangent] + (span ? span / 3 : -Math.abs(point[normal] - a[normal]) / 2) };
  const last = { ...b, [tangent]: b[tangent] - (span ? span / 3 : -Math.abs(point[normal] - a[normal]) / 2) };
  points.splice(segment + 1, 0, first, { ...first, [normal]: point[normal] }, { ...last, [normal]: point[normal] }, last);
  return [
    {
      type: "setElementProps",
      elementId: shape.id,
      props: { ...connectorPathProps(shape, points), ...(shape.routing === "auto" && { routing: "elbow" }) },
    },
  ];
}
/** 経路全体の折れる向きを入れ替え、各辺の中点に近い位置から調整を続ける。 */
export function transposeConnectorPath(shape: ShapeElement): ShapeElement {
  const old = connectorLocalPoints(shape),
    axis = connectorAxis(shape) === "x" ? "y" : "x";
  if (!shapeGeometry(shape).startsWith("bentConnector") || old.length < 4)
    throw new OperationError("invalid-adjustment", "Specify a polyline with adjustment handles.");
  const points = [{ ...old[0]! }];
  for (let i = 0; i < old.length - 3; i++) {
    const normal = i % 2 === 0 ? axis : axis === "x" ? "y" : "x";
    points.push({ ...points.at(-1)!, [normal]: (old[i + 1]![normal] + old[i + 2]![normal]) / 2 });
  }
  const end = old.at(-1)!,
    normal = (old.length - 4) % 2 === 0 ? axis : axis === "x" ? "y" : "x";
  points.push({ ...end, [normal]: points.at(-1)![normal] }, { ...end });
  // 枠は動かさず、ドラッグ入力と同じ座標系で次の操作へ渡す。
  return {
    ...shape,
    connectorPath: {
      axis,
      width: Math.max(1, shape.frame.cx),
      height: Math.max(1, shape.frame.cy),
      points: points.map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) })),
    },
  };
}
/** 端点移動や接続先の移動に追従させる。途中の迂回は保持する。 */
export function connectorEndpointProps(
  shape: ShapeElement,
  ends: { start: LinePoint; end: LinePoint },
): ReturnType<typeof connectorPathProps> {
  const f = shape.frame,
    r = (-f.rot * Math.PI) / 10800000;
  const local = (p: LinePoint) => {
    const x = p.x - f.x - f.cx / 2,
      y = p.y - f.y - f.cy / 2;
    return {
      x: f.cx / 2 + (x * Math.cos(r) - y * Math.sin(r)) * (f.flipH ? -1 : 1),
      y: f.cy / 2 + (x * Math.sin(r) + y * Math.cos(r)) * (f.flipV ? -1 : 1),
    };
  };
  const points = connectorLocalPoints(shape),
    start = local(ends.start),
    end = local(ends.end);
  const firstNormal = connectorAxis(shape) === "x" ? "y" : "x";
  const lastNormal = (points.length - 2) % 2 === 0 ? firstNormal : firstNormal === "x" ? "y" : "x";
  points[0] = start;
  points[1]![firstNormal] = start[firstNormal];
  points[points.length - 1] = end;
  points[points.length - 2]![lastNormal] = end[lastNormal];
  return connectorPathProps(shape, points);
}
