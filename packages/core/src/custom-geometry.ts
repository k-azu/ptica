import { geometryGuideValues } from "@ptica/drawingml/geometry";
import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { ShapeElement } from "./drawing-view.ts";

export interface GeometryVertex {
  index: number;
  path: number;
  command: number;
  point: number;
  x: number;
  y: number;
}
/** 頂点とベジェ制御点を、回転・反転前の図形のEMU座標へ解決する。 */
export function customGeometryVertices(shape: ShapeElement): GeometryVertex[] {
  const geometry = shape.customGeometry;
  if (!geometry) return [];
  const value = geometryGuideValues(geometry, shape.frame.cx, shape.frame.cy, shape.adjustments);
  const vertices: GeometryVertex[] = [];
  for (const [pi, path] of geometry.paths.entries()) {
    const sx = path.w ? shape.frame.cx / Number(path.w) : 1,
      sy = path.h ? shape.frame.cy / Number(path.h) : 1;
    for (const [ci, command] of path.commands.entries()) {
      if (command[0] === "arcTo" || command[0] === "close") continue;
      for (let i = 1; i < command.length; i += 2)
        vertices.push({
          index: vertices.length,
          path: pi,
          command: ci,
          point: (i - 1) / 2,
          x: value(command[i]) * sx,
          y: value(command[i + 1]) * sy,
        });
    }
  }
  return vertices;
}

/** 編集した制御点だけを確定する。他の頂点の式や図形のガイドは変更しない。 */
export function moveCustomGeometryVertex(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[] {
  const geometry = shape.customGeometry,
    vertex = customGeometryVertices(shape)[index];
  if (!geometry || !Number.isInteger(index) || !vertex || !Number.isFinite(point.x) || !Number.isFinite(point.y))
    throw new OperationError("invalid-geometry-vertex", "Supply a freeform control point and finite coordinates.");
  if (point.x === vertex.x && point.y === vertex.y) return [];
  const path = geometry.paths[vertex.path]!;
  if ((path.w && !shape.frame.cx) || (path.h && !shape.frame.cy))
    throw new OperationError("invalid-geometry-vertex", "Cannot move control points of a zero-sized freeform.");
  const x = Math.round(point.x),
    y = Math.round(point.y);
  if (!Number.isSafeInteger(x) || !Number.isSafeInteger(y))
    throw new OperationError("invalid-geometry-vertex", "Control point coordinates are too large.");
  const guides = geometry.guides.map((g) => [...g] as typeof g);
  const references = (value: unknown, token: string): number => {
    if (typeof value === "string") return value.split(/\s+/u).filter((part) => part === token).length;
    if (Array.isArray(value)) return value.reduce((sum, v) => sum + references(v, token), 0);
    if (value && typeof value === "object") return Object.values(value).reduce<number>((sum, v) => sum + references(v, token), 0);
    return 0;
  };
  const coordinate = (target: number, original: number, axis: "X" | "Y", previous: string, size: string | undefined, extent: number) => {
    if (target === original) return previous;
    const local = size ? (target * Number(size)) / extent : target;
    const prefix = `pticaVertex${index}${axis}`;
    const owned = previous.startsWith(prefix) && references(geometry, previous) === 2 ? guides.find((g) => g[0] === previous) : undefined;
    if (Number.isSafeInteger(local) && !owned) return String(local);
    // パスの座標系が小さくてもEMU単位で動かせるよう、整数の式で縮尺を保存する。
    const formula = size ? `*/ ${target} ${size} ${extent}` : `val ${target}`;
    if (owned) {
      owned[1] = formula;
      return owned[0];
    }
    let name = prefix;
    for (let i = 1; references(geometry, name); i++) name = `${prefix}_${i}`;
    guides.push([name, formula]);
    return name;
  };
  const commands = path.commands.map((command, i) => {
    if (i !== vertex.command) return command;
    const next = [...command] as typeof command;
    next[1 + vertex.point * 2] = coordinate(x, vertex.x, "X", command[1 + vertex.point * 2]!, path.w, shape.frame.cx);
    next[2 + vertex.point * 2] = coordinate(y, vertex.y, "Y", command[2 + vertex.point * 2]!, path.h, shape.frame.cy);
    return next;
  });
  const paths = geometry.paths.map((p, i) => (i === vertex.path ? { ...p, commands } : p));
  return [{ type: "setElementProps", elementId: shape.id, props: { customGeometry: { ...geometry, guides, paths } } }];
}
