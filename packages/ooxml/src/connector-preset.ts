import {
  connectorLocalPoints,
  createFrame,
  isCurvedConnector,
  lineEndpoints,
  normalizeAngle,
  points,
  type ShapeElement,
} from "@ptica/core/engine";
import { attrs } from "./xml.ts";

export const CONNECTOR_NS = "urn:ptica:ooxml:connector:1";
const CONNECTOR_EXT = "{E36E2B14-F92E-4F15-A38F-7D21BF4ECAB9}";
/** The preset for a route with each number of segments. A curve has the bends, adjustments and frame of the elbow. */
const ELBOWS = ["bentConnector3", "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5"] as const;
const CURVES = ["curvedConnector3", "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5"] as const;

export function isElbowPreset(name: string | undefined): name is (typeof ELBOWS)[number] {
  return ELBOWS.some((preset) => preset === name);
}
export function isRoutePreset(name: string | undefined): name is (typeof ELBOWS | typeof CURVES)[number] {
  return isElbowPreset(name) || CURVES.some((preset) => preset === name);
}

export function connectorExtension(attributes: Record<string, string | number | undefined>) {
  return `<a:ext uri="${CONNECTOR_EXT}"><cx:connector xmlns:cx="${CONNECTOR_NS}"${attrs(attributes)}/></a:ext>`;
}

/** 各部分を標準カギ線に収める。同軸の迂回に必要な仮の1pt枠を避け、その中で最少の本数を選ぶ。 */
export function splitConnector(shape: ShapeElement): ShapeElement[] {
  const path = shape.connectorPath!;
  const points = connectorLocalPoints(shape);
  const lastIndex = points.length - 1;
  const cost = Array<number>(points.length).fill(Infinity);
  const steps = Array<number>(points.length).fill(0);
  cost[lastIndex] = 0;
  for (let start = lastIndex - 2; start >= 0; start--) {
    for (let edges = Math.min(5, lastIndex - start); edges >= 2; edges--) {
      const end = start + edges;
      const padded = (["x", "y"] as const).some((axis) => {
        const span = Math.abs(points[end]![axis] - points[start]![axis]);
        return (
          axisExtent(
            span,
            points.slice(start + 1, end).map((p) => p[axis] - points[start]![axis]),
          ) !== Math.round(span)
        );
      });
      const next = cost[end]! + 1 + (padded ? points.length : 0);
      if (next < cost[start]!) {
        cost[start] = next;
        steps[start] = edges;
      }
    }
  }
  const parts: ShapeElement[] = [];
  for (let start = 0, remaining = path.points.length - 1; remaining > 0; ) {
    const edges = steps[start]!;
    const first = start === 0,
      last = edges === remaining;
    parts.push({
      ...shape,
      connectorPath: {
        ...path,
        axis: start % 2 ? (path.axis === "x" ? "y" : "x") : path.axis,
        points: path.points.slice(start, start + edges + 1),
      },
      connections: {
        ...(first && shape.connections?.start && { start: shape.connections.start }),
        ...(last && shape.connections?.end && { end: shape.connections.end }),
      },
      line:
        shape.line.kind === "none"
          ? shape.line
          : {
              ...shape.line,
              headEnd: first ? shape.line.headEnd : { ...shape.line.headEnd, type: "none" },
              tailEnd: last ? shape.line.tailEnd : { ...shape.line.tailEnd, type: "none" },
            },
    });
    start += edges;
    remaining -= edges;
  }
  return parts;
}

// 同じ高さ・幅の迂回は端点間の寸法が0になる。PowerPointの保存例と同じ1ptの枠で枠外の折れ位置を表す。
// ごく小さい寸法でも調整値がDrawingMLの符号付き整数を超えないようにする。
function axisExtent(span: number, bends: number[]) {
  const extent = Math.round(span);
  return bends.some((offset) => offset !== 0 && (!extent || Math.abs((offset / extent) * 100000) > 2147483647))
    ? Math.max(extent, points(1))
    : extent;
}

export function presetDimensions(width: number, height: number, bends: number[]) {
  return {
    cx: axisExtent(
      width,
      bends.filter((_, i) => i % 2 === 0),
    ),
    cy: axisExtent(
      height,
      bends.filter((_, i) => i % 2 === 1),
    ),
  };
}

export function presetAdjustments(cx: number, cy: number, bends: number[]) {
  return Object.fromEntries(
    bends.map((offset, i) => {
      const span = i % 2 ? cy : cx;
      return [`adj${i + 1}`, span ? Math.round((offset / span) * 100000) : 50000];
    }),
  );
}

export function nativeConnector(shape: ShapeElement) {
  const { connectorPath: path, ...base } = shape;
  if (!path || path.points.length > 6) return;
  // 標準プリセットは横方向に出発する。直線も伸ばした折れ線として保持し、縦始まりは90度回転する。
  const vertices = connectorLocalPoints(shape);
  const geometry = (isCurvedConnector(shape) ? CURVES : ELBOWS)[vertices.length - 2]!;
  const vertical = path.axis === "y";
  const u = vertical ? "y" : "x",
    v = vertical ? "x" : "y";
  const start = vertices[0]!,
    end = vertices.at(-1)!;
  const du = end[u] - start[u],
    dv = end[v] - start[v];
  const width = Math.abs(du),
    height = Math.abs(dv);
  const bends =
    vertices.length === 2
      ? [width / 2]
      : vertices.slice(1, -2).map((p, i) => (i % 2 ? (p[v] - start[v]) * (dv < 0 ? -1 : 1) : (p[u] - start[u]) * (du < 0 ? -1 : 1)));
  const { cx, cy } = presetDimensions(width, height, bends);
  const frame = {
    ...createFrame(0, 0, cx, cy),
    rot: normalizeAngle(shape.frame.rot + (vertical ? 5400000 : 0)),
    flipH: du < 0 !== (vertical ? shape.frame.flipV : shape.frame.flipH),
    flipV: dv < 0 !== (vertical ? !shape.frame.flipH : shape.frame.flipV),
  };
  const anchor = lineEndpoints(shape).start;
  const offset = lineEndpoints({ ...base, geometry, frame }).start;
  frame.x = anchor.x - offset.x;
  frame.y = anchor.y - offset.y;
  const adjustments = presetAdjustments(frame.cx, frame.cy, bends);
  // 標準の調整値は整数の比率。再読込用に丸める前の寸法と折れ位置だけを補う。
  const exact = [width, height, ...bends].join(" ");
  return { geometry, frame, adjustments, exact };
}
