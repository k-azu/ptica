import { connectorPoints } from "@ptica/drawingml/geometry";
import type { LinePoint } from "./connectors.ts";
import type { Connection, Frame, ShapeElement, SlideElement } from "./drawing-view.ts";
import { angleRadians } from "./geometry.ts";
import { presetConnection, shapeGeometry } from "./preset-geometry.ts";

/** The corners of the longest route that a curve can have: that of curvedConnector5, with its two ends. */
export const MAX_CURVE_CORNERS = 6;

export function connectorFramePoint(f: Frame, p: LinePoint): LinePoint {
  const r = angleRadians(f.rot);
  const x = (p.x - f.cx / 2) * (f.flipH ? -1 : 1),
    y = (p.y - f.cy / 2) * (f.flipV ? -1 : 1);
  // Drop the trigonometric error at right angles so that half EMUs always round the same way.
  const cos = f.rot % 5400000 === 0 ? Math.round(Math.cos(r)) : Math.cos(r),
    sin = f.rot % 5400000 === 0 ? Math.round(Math.sin(r)) : Math.sin(r);
  return { x: f.x + f.cx / 2 + x * cos - y * sin, y: f.y + f.cy / 2 + x * sin + y * cos };
}
export function connectorLocalPoints(shape: ShapeElement): LinePoint[] {
  if (shape.connectorPath) {
    const p = shape.connectorPath;
    return p.points.map((point) => ({ x: (point.x * shape.frame.cx) / p.width, y: (point.y * shape.frame.cy) / p.height }));
  }
  const g = shapeGeometry(shape);
  return connectorPoints(g, shape.frame.cx, shape.frame.cy, shape.adjustments);
}
/** The corners of the route of a connector, in the coordinates of its parent. A curve rounds them. */
export function connectorPathPoints(shape: ShapeElement): LinePoint[] {
  return connectorLocalPoints(shape).map((p) => connectorFramePoint(shape.frame, p));
}

function transform(frame: Frame, x: number, y: number): LinePoint {
  const p = connectorFramePoint(frame, { x, y });
  return { x: Math.round(p.x), y: Math.round(p.y) };
}
export function lineEndpoints(line: ShapeElement): { start: LinePoint; end: LinePoint } {
  if (line.connectorPath) {
    const p = connectorLocalPoints(line);
    return { start: transform(line.frame, p[0]!.x, p[0]!.y), end: transform(line.frame, p.at(-1)!.x, p.at(-1)!.y) };
  }
  const inverse = line.geometry === "lineInv";
  return {
    start: transform(line.frame, 0, inverse ? line.frame.cy : 0),
    end: transform(line.frame, line.frame.cx, inverse ? 0 : line.frame.cy),
  };
}
export function connectionPoint(el: SlideElement, side: Connection["side"]): LinePoint {
  const f = el.frame;
  if (el.type === "shape") {
    const p = presetConnection(el, side);
    return transform(f, p.x, p.y);
  }
  return transform(f, side === "left" ? 0 : side === "right" ? f.cx : f.cx / 2, side === "top" ? 0 : side === "bottom" ? f.cy : f.cy / 2);
}
