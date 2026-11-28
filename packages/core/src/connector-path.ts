import { connectorPoints } from "@ptica/drawingml/geometry";
import type { LinePoint } from "./connectors.ts";
import type { Connection, Frame, ShapeElement, SlideElement } from "./drawing-view.ts";
import { presetConnection, shapeGeometry } from "./preset-geometry.ts";

export function connectorFramePoint(f: Frame, p: LinePoint): LinePoint {
  const r = (f.rot * Math.PI) / 10800000;
  const x = (p.x - f.cx / 2) * (f.flipH ? -1 : 1),
    y = (p.y - f.cy / 2) * (f.flipV ? -1 : 1);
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
/** コネクタの直線部分の頂点。同じ親要素の座標で返す。曲線は含めない。 */
export function connectorPathPoints(shape: ShapeElement): LinePoint[] {
  return connectorLocalPoints(shape).map((p) => connectorFramePoint(shape.frame, p));
}

function transform(frame: Frame, x: number, y: number): LinePoint {
  const rad = ((frame.rot / 60000) * Math.PI) / 180,
    dx = (x - frame.cx / 2) * (frame.flipH ? -1 : 1),
    dy = (y - frame.cy / 2) * (frame.flipV ? -1 : 1);
  // 直角の三角関数の誤差を除き、半EMUの丸め方向を安定させる。
  const cos = frame.rot % 5400000 === 0 ? Math.round(Math.cos(rad)) : Math.cos(rad);
  const sin = frame.rot % 5400000 === 0 ? Math.round(Math.sin(rad)) : Math.sin(rad);
  return {
    x: Math.round(frame.x + frame.cx / 2 + dx * cos - dy * sin),
    y: Math.round(frame.y + frame.cy / 2 + dx * sin + dy * cos),
  };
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
