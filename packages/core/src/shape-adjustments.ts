import { geometryGuideValues, presetDefinition } from "@ptica/drawingml/geometry";
import { OperationError } from "./apply.ts";
import { bentByHand, connectorBendAxis, connectorPathProps, moveConnectorBend } from "./connector-edit.ts";
import { connectorLocalPoints } from "./connector-path.ts";
import {
  addCustomGeometryPoint,
  bendCustomGeometrySegment,
  customGeometryPoints,
  customGeometrySegments,
  moveCustomGeometryVertex,
  removeCustomGeometryPoint,
  straightenCustomGeometrySegment,
} from "./custom-geometry.ts";
import type { Operation } from "./drawing-operations.ts";
import type { ShapeElement } from "./drawing-view.ts";
import { isRoutedConnector, shapeAdjustmentValues, shapeGeometry } from "./preset-geometry.ts";

export interface ShapeAdjustment {
  name: string;
  axis: "x" | "y" | "radius" | "angle";
  value: number;
  min: number;
  max: number;
}
export interface ShapeAdjustmentHandle {
  index: number;
  kind: "xy" | "polar" | "vertex";
  /** 回転・反転前の図形左上からのEMU座標。 */
  x: number;
  y: number;
  controls: ShapeAdjustment[];
  /** For a control point of a freeform, the handles of the points whose curve it bends. */
  anchors?: readonly number[];
}
/**
 * 標準の調整位置・現在値・調整範囲。文書に未指定の値はプリセットの既定値を使う。The last point of a closed freeform shows
 * once with the first, so an index can be missing.
 */
export function shapeAdjustmentHandles(shape: ShapeElement): ShapeAdjustmentHandle[] {
  if (shape.connectorPath) {
    const points = connectorLocalPoints(shape);
    return points.slice(1, -2).map((a, index) => {
      const b = points[index + 2]!,
        axis = connectorBendAxis(shape, index);
      return {
        index,
        kind: "xy",
        x: (a.x + b.x) / 2,
        y: (a.y + b.y) / 2,
        controls: [{ name: `bend${index}`, axis, value: a[axis], min: -2147483647, max: 2147483647 }],
      };
    });
  }
  const definition = shape.customGeometry ?? presetDefinition(shapeGeometry(shape));
  const value = geometryGuideValues(definition, shape.frame.cx, shape.frame.cy, shape.adjustments);
  const handles: ShapeAdjustmentHandle[] = definition.handles.map((h, index) => ({
    index,
    kind: h.kind,
    x: value(h.position[0]),
    y: value(h.position[1]),
    controls: h.controls.map((c) => ({ name: c.name, axis: c.axis, value: value(c.name), min: value(c.min), max: value(c.max) })),
  }));
  return [
    ...handles,
    ...customGeometryPoints(shape).map(({ index, x, y, anchors }) => ({
      index: handles.length + index,
      kind: "vertex" as const,
      x,
      y,
      controls: [],
      ...(anchors && { anchors: anchors.map((anchor) => handles.length + anchor) }),
    })),
  ];
}
/** Changes the points of freeforms by the indexes that shapeAdjustmentHandles gives them. */
export const shapePoints = {
  segments: (shape: ShapeElement) => {
    const first = shape.customGeometry?.handles.length ?? 0;
    const handles = (vertices: readonly number[]) => vertices.map((vertex) => first + vertex);
    return customGeometrySegments(shape).map((segment) => ({
      ...segment,
      ends: handles(segment.ends),
      controls: handles(segment.controls),
    }));
  },
  bend: bendCustomGeometrySegment,
  straighten: straightenCustomGeometrySegment,
  add(shape: ShapeElement, segment: number, place?: { x: number; y: number }) {
    const { operations, vertex } = addCustomGeometryPoint(shape, segment, place);
    return { operations, handle: shape.customGeometry!.handles.length + vertex };
  },
  remove: (shape: ShapeElement, handle: number) => removeCustomGeometryPoint(shape, handle - shape.customGeometry!.handles.length),
};
const clamp = (v: number, min: number, max: number) => Math.max(min, Math.min(max, v));

/** 調整値を整数で保存する。相互依存する上下限もガイド式から再計算する。 */
export function setShapeAdjustments(shape: ShapeElement, values: Readonly<Record<string, number>>): Operation[] {
  if (shape.connectorPath) {
    if (!Object.keys(values).length) return [];
    const points = connectorLocalPoints(shape),
      handles = shapeAdjustmentHandles(shape);
    for (const [name, value] of Object.entries(values)) {
      const h = handles.find((h) => h.controls[0]!.name === name);
      if (!h || !Number.isFinite(value))
        throw new OperationError("invalid-adjustment", "Supply a supported polyline adjustment name and a finite value.");
      const axis = connectorBendAxis(shape, h.index);
      points[h.index + 1]![axis] = value;
      points[h.index + 2]![axis] = value;
    }
    return [
      {
        type: "setElementProps",
        elementId: shape.id,
        props: { ...connectorPathProps(shape, points), ...bentByHand(shape) },
      },
    ];
  }
  const definition = shape.customGeometry ?? presetDefinition(shapeGeometry(shape));
  const names = new Set(definition.handles.flatMap((h) => h.controls.map((c) => c.name)));
  for (const [name, value] of Object.entries(values))
    if (!names.has(name) || !Number.isFinite(value))
      throw new OperationError("invalid-adjustment", "Supply a supported shape adjustment name and a finite value.");
  const adjustments = {
    ...shape.adjustments,
    ...Object.fromEntries(Object.entries(values).map(([k, v]) => [k, Math.round(clamp(v, -2147483647, 2147483647))])),
  };
  for (let pass = 0; pass < 8; pass++) {
    let changed = false;
    for (const h of shapeAdjustmentHandles({ ...shape, adjustments }))
      for (const c of h.controls) {
        const next = Math.round(clamp(c.value, Math.ceil(c.min), Math.floor(c.max)));
        if (next !== c.value) {
          adjustments[c.name] = next;
          changed = true;
        }
      }
    if (!changed) break;
  }
  if (
    Object.keys(adjustments).length === Object.keys(shape.adjustments).length &&
    Object.entries(adjustments).every(([k, v]) => shape.adjustments[k] === v)
  )
    return [];
  if (shape.customGeometry) {
    const original = shapeAdjustmentValues(shape);
    if (Object.entries(adjustments).every(([name, value]) => original[name] === value)) return [];
    return [
      {
        type: "setElementProps",
        elementId: shape.id,
        props: {
          adjustments: {},
          customGeometry: {
            ...shape.customGeometry,
            adjustments: shape.customGeometry.adjustments.map(([name, formula]) => [
              name,
              Object.hasOwn(adjustments, name) ? `val ${adjustments[name]}` : formula,
            ]),
          },
        },
      },
    ];
  }
  return [{ type: "setElementProps", elementId: shape.id, props: { adjustments } }];
}

/** ハンドル位置から調整値へ逆変換する。XYは二分探索、極座標は軌跡上の最近点を求める。 */
export function moveShapeAdjustment(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[] {
  if (!Number.isInteger(index) || !Number.isFinite(point.x) || !Number.isFinite(point.y))
    throw new OperationError("invalid-adjustment", "Supply an adjustment handle and finite coordinates.");
  if (shape.connectorPath) return moveConnectorBend(shape, index, point);
  const definition = shape.customGeometry ?? presetDefinition(shapeGeometry(shape));
  if (shape.customGeometry && index >= definition.handles.length)
    return moveCustomGeometryVertex(shape, index - definition.handles.length, point);
  const def = definition.handles[index];
  if (!def) throw new OperationError("invalid-adjustment", "Adjustment handle not found.");
  const adjustments = { ...shape.adjustments };
  const at = (name: string, n: number) => {
    const value = geometryGuideValues(definition, shape.frame.cx, shape.frame.cy, { ...adjustments, [name]: n });
    return { x: value(def.position[0]), y: value(def.position[1]) };
  };
  const initial = shapeAdjustmentHandles(shape)[index]!;
  if (
    isRoutedConnector(shape) &&
    initial.controls.some((c) => (c.axis === "x" && shape.frame.cx === 0) || (c.axis === "y" && shape.frame.cy === 0))
  )
    return moveConnectorBend(shape, index, point);
  const angle = initial.controls.find((c) => c.axis === "angle"),
    radius = initial.controls.find((c) => c.axis === "radius");
  if (angle && radius) {
    const a = at(angle.name, angle.min),
      b = at(angle.name, angle.min + (angle.max - angle.min) / 3),
      c = at(angle.name, angle.min + (2 * (angle.max - angle.min)) / 3);
    // 半径が端点にあると軌跡が一点や直線になる。仮の半径から方向を先に求める。
    const area = (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x);
    if (Math.abs(area) < Math.max(shape.frame.cx, shape.frame.cy, 1) ** 2 * 1e-10) adjustments[radius.name] = (radius.min + radius.max) / 2;
  }
  for (let pass = 0; pass < 6; pass++) {
    const before = JSON.stringify(adjustments);
    const handle = shapeAdjustmentHandles({ ...shape, adjustments })[index]!;
    for (const c of [...handle.controls].sort((a, b) => Number(b.axis === "angle") - Number(a.axis === "angle"))) {
      let lo = c.min,
        hi = c.max;
      if (hi <= lo) continue;
      let best = c.value;
      if (c.axis === "x" || c.axis === "y") {
        const axis = c.axis,
          a = at(c.name, lo)[axis],
          b = at(c.name, hi)[axis];
        if (Math.abs(a - b) < 1e-8) continue;
        const target = clamp(point[axis], Math.min(a, b), Math.max(a, b));
        for (let i = 0; i < 48; i++) {
          const mid = (lo + hi) / 2,
            position = at(c.name, mid)[axis];
          if (position < target === a < b) lo = mid;
          else hi = mid;
        }
        best = (lo + hi) / 2;
      } else {
        const score = (n: number) => {
          const p = at(c.name, n);
          return (p.x - point.x) ** 2 + (p.y - point.y) ** 2;
        };
        let distance = score(best);
        const steps = 32,
          step = (hi - lo) / steps;
        for (let i = 0; i <= steps; i++) {
          const n = lo + i * step,
            d = score(n);
          if (d < distance) {
            best = n;
            distance = d;
          }
        }
        // 周回する角度や複数の極小値がある軌跡でも、粗探索で選んだ区間を狭める。
        const start = lo;
        lo = Math.max(start, best - step);
        hi = Math.min(hi, best + step);
        for (let i = 0; i < 40; i++) {
          const a = lo + (hi - lo) / 3,
            b = hi - (hi - lo) / 3;
          if (score(a) < score(b)) hi = b;
          else lo = a;
        }
        const refined = (lo + hi) / 2;
        if (score(refined) < distance) best = refined;
      }
      adjustments[c.name] = Math.round(best);
    }
    if (JSON.stringify(adjustments) === before) break;
  }
  if (def.kind === "polar" && def.controls.length === 2) {
    // 角度と半径が連動する楕円では、最後に2変数を同時に解いて残差を除く。
    for (let i = 0; i < 10; i++) {
      const h = shapeAdjustmentHandles({ ...shape, adjustments })[index]!,
        [a, b] = h.controls as [ShapeAdjustment, ShapeAdjustment];
      const ex = point.x - h.x,
        ey = point.y - h.y,
        error = ex * ex + ey * ey;
      if (error < 1) break;
      const derivative = (c: ShapeAdjustment) => {
        const step = Math.max(1, Math.min((c.max - c.min) * 0.0001, Math.abs(c.value) * 0.001 + 1));
        const lo = clamp(c.value - step, c.min, c.max),
          hi = clamp(c.value + step, c.min, c.max);
        if (hi === lo) return { x: 0, y: 0 };
        const l = at(c.name, lo),
          r = at(c.name, hi);
        return { x: (r.x - l.x) / (hi - lo), y: (r.y - l.y) / (hi - lo) };
      };
      const u = derivative(a),
        v = derivative(b),
        det = u.x * v.y - u.y * v.x;
      if (Math.abs(det) < 1e-14) break;
      const da = (ex * v.y - ey * v.x) / det,
        db = (ey * u.x - ex * u.y) / det;
      let improved = false;
      for (let factor = 1; factor >= 1 / 64; factor /= 2) {
        adjustments[a.name] = Math.round(clamp(a.value + da * factor, a.min, a.max));
        adjustments[b.name] = Math.round(clamp(b.value + db * factor, b.min, b.max));
        const p = shapeAdjustmentHandles({ ...shape, adjustments })[index]!;
        if ((p.x - point.x) ** 2 + (p.y - point.y) ** 2 < error) {
          improved = true;
          break;
        }
      }
      if (!improved) {
        adjustments[a.name] = a.value;
        adjustments[b.name] = b.value;
        break;
      }
    }
  }
  return setShapeAdjustments(
    shape,
    Object.fromEntries(def.controls.map((c) => [c.name, adjustments[c.name] ?? initial.controls.find((v) => v.name === c.name)!.value])),
  );
}
