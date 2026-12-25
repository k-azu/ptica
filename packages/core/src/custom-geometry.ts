import { arcEnd, geometryGuideValues } from "@ptica/drawingml/geometry";
import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { ShapeElement } from "./drawing-view.ts";

type Geometry = NonNullable<ShapeElement["customGeometry"]>;
type Command = Geometry["paths"][number]["commands"][number];
interface Point {
  x: number;
  y: number;
}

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
    const { sx, sy } = pathScale(shape, path);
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
/** EMU of the shape for one unit of a path. */
const pathScale = ({ frame }: ShapeElement, path: Geometry["paths"][number]) => ({
  sx: path.w ? frame.cx / Number(path.w) : 1,
  sy: path.h ? frame.cy / Number(path.h) : 1,
});

/** A point of a path. One that is new or moved has no tokens, and the moved one keeps what it was. */
interface PathPoint extends Point {
  readonly tokens?: readonly [string, string];
  readonly was?: PathPoint;
  readonly vertex?: number;
}
interface Segment {
  /** What the document has for it. One that changed has none, and neither has the line that close draws by itself. */
  readonly command?: Command;
  readonly kind: "line" | "quad" | "cubic" | "arc";
  readonly from: PathPoint;
  readonly controls: readonly PathPoint[];
  readonly to: PathPoint;
  /** The line back to the start that close draws by itself. */
  readonly closing?: boolean;
}
interface Subpath {
  readonly start: PathPoint;
  /** Without one, the subpath goes on where the one before it closed. */
  readonly moveTo?: Command;
  readonly segments: readonly Segment[];
  readonly closed: boolean;
}

const near = (a: Point, b: Point) => Math.hypot(a.x - b.x, a.y - b.y) < 1;
const between = (a: Point, b: Point, t: number): Point => ({ x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t });

/** The paths of a freeform, as the points on the outline and what connects them. */
function readPaths(shape: ShapeElement): Subpath[][] {
  const geometry = shape.customGeometry;
  if (!geometry) return [];
  const value = geometryGuideValues(geometry, shape.frame.cx, shape.frame.cy, shape.adjustments);
  const vertices = customGeometryVertices(shape);
  let vertex = 0;
  return geometry.paths.map((path) => {
    const { sx, sy } = pathScale(shape, path);
    const subpaths: Subpath[] = [];
    let start: PathPoint = { x: 0, y: 0 },
      moveTo: Command | undefined,
      segments: Segment[] = [];
    const end = (closed: boolean) => {
      const last = segments.at(-1)?.to;
      if (closed && last && !near(last, start)) segments.push({ kind: "line", from: last, controls: [], to: start, closing: true });
      if (moveTo || segments.length || closed) subpaths.push({ start, ...(moveTo && { moveTo }), segments, closed });
      moveTo = undefined;
      segments = [];
    };
    for (const command of path.commands) {
      const [name, ...tokens] = command;
      const from = segments.at(-1)?.to ?? start;
      if (name === "close") end(true);
      else if (name === "arcTo") {
        const [rx = 0, ry = 0, angle = 0, sweep = 0] = tokens.map(value);
        const to = arcEnd({ x: sx && from.x / sx, y: sy && from.y / sy }, rx, ry, angle, sweep);
        segments.push({ command, kind: "arc", from, controls: [], to: { x: to.x * sx, y: to.y * sy } });
      } else {
        const points = Array.from({ length: tokens.length / 2 }, (_, i): PathPoint => {
          const { x, y } = vertices[vertex]!;
          return { x, y, tokens: [tokens[i * 2]!, tokens[i * 2 + 1]!], vertex: vertex++ };
        });
        const to = points.pop()!;
        if (name === "moveTo") {
          end(false);
          start = to;
          moveTo = command;
        } else segments.push({ command, kind: points.length > 1 ? "cubic" : points.length ? "quad" : "line", from, controls: points, to });
      }
    }
    end(false);
    return subpaths;
  });
}

/** Whether a closed path comes back to its first point by itself. The person sees the two as one point. */
const isJoined = ({ closed, segments, start }: Subpath) => closed && segments.length > 0 && near(segments.at(-1)!.to, start);

/** A guide that an edit made for a coordinate that the units of the path cannot tell. */
const OWN_GUIDE = /^pticaVertex\d+[XY](?:_\d+)?$/;
/** How many times each name and number stands in a geometry. */
function countTokens(value: unknown, counts = new Map<string, number>()): Map<string, number> {
  if (typeof value === "string") for (const token of value.split(/\s+/u)) counts.set(token, (counts.get(token) ?? 0) + 1);
  else if (value && typeof value === "object") for (const part of Object.values(value)) countTokens(part, counts);
  return counts;
}

/**
 * The operation that stores one path anew. What did not change keeps the formulas that the document has for it. Also
 * returns the vertex of `chosen`, one of the points.
 */
function writePath(
  shape: ShapeElement,
  index: number,
  subpaths: readonly Subpath[],
  chosen?: PathPoint,
): { operations: Operation[]; vertex: number | undefined } {
  const geometry = shape.customGeometry!;
  const path = geometry.paths[index]!;
  if ((path.w && !shape.frame.cx) || (path.h && !shape.frame.cy))
    throw new OperationError("invalid-geometry-vertex", "Cannot move control points of a zero-sized freeform.");
  const used = countTokens(geometry);
  const guides = geometry.guides.map((guide) => [...guide] as typeof guide);
  let vertex = geometry.paths.slice(0, index).reduce((sum, { commands }) => sum + commands.reduce((n, c) => n + countOf(c), 0), 0);
  let found: number | undefined;
  const coordinate = (target: number, size: string | undefined, extent: number, previous: string | undefined, axis: "X" | "Y") => {
    const local = size ? (target * Number(size)) / extent : target;
    // Where the guide is defined, and here.
    const own = previous && OWN_GUIDE.test(previous) && used.get(previous) === 2 && guides.find((guide) => guide[0] === previous);
    if (Number.isSafeInteger(local) && !own) return String(local);
    // パスの座標系が小さくてもEMU単位で動かせるよう、整数の式で縮尺を保存する。
    const formula = size ? `*/ ${target} ${size} ${extent}` : `val ${target}`;
    if (own) {
      own[1] = formula;
      return own[0];
    }
    const prefix = `pticaVertex${vertex}${axis}`;
    let name = prefix;
    for (let i = 1; used.has(name) || guides.some((guide) => guide[0] === name); i++) name = `${prefix}_${i}`;
    guides.push([name, formula]);
    return name;
  };
  const tokens = (point: PathPoint): [string, string] => {
    if (point === chosen) found = vertex;
    let written = point.tokens as [string, string] | undefined;
    if (!written) {
      const x = Math.round(point.x),
        y = Math.round(point.y);
      if (!Number.isSafeInteger(x) || !Number.isSafeInteger(y))
        throw new OperationError("invalid-geometry-vertex", "Control point coordinates are too large.");
      const { was } = point;
      written = [
        was?.tokens && point.x === was.x ? was.tokens[0] : coordinate(x, path.w, shape.frame.cx, was?.tokens?.[0], "X"),
        was?.tokens && point.y === was.y ? was.tokens[1] : coordinate(y, path.h, shape.frame.cy, was?.tokens?.[1], "Y"),
      ];
    }
    vertex++;
    return written;
  };
  const commands = subpaths.flatMap(({ start, moveTo, segments, closed }): Command[] => [
    ...(moveTo || !start.tokens ? [["moveTo", ...tokens(start)] as Command] : []),
    ...segments.flatMap(({ command, kind, controls, to, closing }): Command[] => {
      if (closing) return [];
      if (kind === "arc") return [command!];
      const name = { line: "lnTo", quad: "quadBezTo", cubic: "cubicBezTo" }[kind];
      return [[name, ...[...controls, to].flatMap(tokens)] as Command];
    }),
    ...(closed ? [["close"] as Command] : []),
  ]);
  const paths = geometry.paths.map((p, i) => (i === index ? { ...p, commands } : p));
  const next: Geometry = { ...geometry, guides, paths };
  // The guide of a point that went away has no use left.
  const left = countTokens(next);
  next.guides = next.guides.filter(([name]) => !(OWN_GUIDE.test(name) && used.get(name) === 2 && left.get(name) === 1));
  return { operations: [{ type: "setElementProps", elementId: shape.id, props: { customGeometry: next } }], vertex: found };
}
/** How many vertices a command has. */
const countOf = ([name, ...tokens]: Command) => (name === "arcTo" ? 0 : tokens.length / 2);

const invalidVertex = () => new OperationError("invalid-geometry-vertex", "Supply a freeform control point and finite coordinates.");

/**
 * Moves a point of a freeform. A point on the outline takes along the control points that bend the curve there, and a
 * control point moves alone. Every other point keeps the formulas that the document has for it.
 */
export function moveCustomGeometryVertex(shape: ShapeElement, index: number, point: { x: number; y: number }): Operation[] {
  const vertex = customGeometryVertices(shape)[index];
  if (!Number.isInteger(index) || !vertex || !Number.isFinite(point.x) || !Number.isFinite(point.y)) throw invalidVertex();
  const by = { x: point.x - vertex.x, y: point.y - vertex.y };
  if (!by.x && !by.y) return [];
  const subpaths = readPaths(shape)[vertex.path]!;
  const moved = new Set<number | undefined>([index]);
  for (const subpath of subpaths) {
    const { segments, start } = subpath;
    const last = segments.at(-1);
    if (isJoined(subpath) && (moved.has(start.vertex) || moved.has(last?.to.vertex))) moved.add(start.vertex).add(last?.to.vertex);
    for (const { kind, from, controls, to } of segments) {
      if (kind !== "cubic") continue;
      if (moved.has(from.vertex)) moved.add(controls[0]!.vertex);
      if (moved.has(to.vertex)) moved.add(controls[1]!.vertex);
    }
  }
  moved.delete(undefined);
  const move = (p: PathPoint): PathPoint => {
    if (!moved.has(p.vertex)) return p;
    return p.vertex === index ? { ...point, was: p } : { x: p.x + by.x, y: p.y + by.y, was: p };
  };
  return writePath(
    shape,
    vertex.path,
    subpaths.map((subpath) => ({
      ...subpath,
      start: move(subpath.start),
      segments: subpath.segments.map((s) => ({ ...s, from: move(s.from), controls: s.controls.map(move), to: move(s.to) })),
    })),
  ).operations;
}

/** A point of a freeform that a person sees. The last point of a closed path shows once, together with the first. */
export interface GeometryPoint extends Point {
  /** The index of its vertex. */
  index: number;
  /** For a control point, the points on the outline whose curve it bends. A point on the outline has none. */
  anchors?: readonly number[];
}
export function customGeometryPoints(shape: ShapeElement): GeometryPoint[] {
  const points = new Map<number, GeometryPoint>();
  const add = ({ x, y, vertex }: PathPoint, anchors?: readonly (number | undefined)[]) => {
    if (vertex !== undefined)
      points.set(vertex, { index: vertex, x, y, ...(anchors && { anchors: anchors.filter((anchor) => anchor !== undefined) }) });
  };
  for (const subpath of readPaths(shape).flat()) {
    const { start, segments } = subpath;
    const last = isJoined(subpath) ? segments.at(-1)!.to : undefined;
    if (subpath.moveTo) add(start);
    for (const { kind, from, controls, to } of segments) {
      const [a, b] = [from.vertex, to === last ? start.vertex : to.vertex];
      if (kind === "cubic") {
        add(controls[0]!, [a]);
        add(controls[1]!, [b]);
      } else if (kind === "quad") add(controls[0]!, [a, b]);
      if (to !== last && to !== start) add(to);
    }
  }
  return [...points.values()].sort((a, b) => a.index - b.index);
}

/** A line or a curve between two points of a freeform. */
export interface GeometrySegment extends Point {
  index: number;
  /** The outline as an SVG path. This and the middle, x and y, are in EMU from the top left of the shape, unturned. */
  d: string;
  curved: boolean;
  /** The vertices at its ends, and of its control points. The end of an arc has none. */
  ends: readonly number[];
  controls: readonly number[];
}
interface Place {
  readonly path: number;
  readonly subpath: number;
  readonly segment: number;
}
/** The lines and curves that a person can bend and put a point on, in their order, with where each is. */
const segmentsOf = (paths: readonly (readonly Subpath[])[]) =>
  paths.flatMap((subpaths, path) =>
    subpaths.flatMap((subpath, s) =>
      subpath.segments.flatMap((segment, i) =>
        segment.kind === "arc" ? [] : [{ subpath, segment, place: { path, subpath: s, segment: i } satisfies Place }],
      ),
    ),
  );

/** The point at t of a line or a curve. */
function pointAt({ from, controls, to }: Segment, t: number): Point {
  let points: Point[] = [from, ...controls, to];
  while (points.length > 1) points = points.slice(1).map((p, i) => between(points[i]!, p, t));
  return points[0]!;
}

export function customGeometrySegments(shape: ShapeElement): GeometrySegment[] {
  return segmentsOf(readPaths(shape)).map(({ segment, subpath }, index) => {
    const { from, controls, to } = segment;
    const at = (...points: Point[]) => points.map(({ x, y }) => `${x} ${y}`).join(" ");
    const end = isJoined(subpath) && segment === subpath.segments.at(-1) ? subpath.start : to;
    return {
      index,
      d: `M ${at(from)} ${["L", "Q", "C"][controls.length]} ${at(...controls, to)}`,
      ...pointAt(segment, 0.5),
      curved: controls.length > 0,
      ends: [from.vertex, end.vertex].filter((vertex) => vertex !== undefined),
      controls: controls.map(({ vertex }) => vertex!),
    };
  });
}

/** Where on a segment, from 0 to 1, a point is nearest. */
function nearest(segment: Segment, point: Point): number {
  const distance = (t: number) => {
    const p = pointAt(segment, t);
    return Math.hypot(p.x - point.x, p.y - point.y);
  };
  const steps = 64;
  let best = 0;
  for (let i = 1; i <= steps; i++) if (distance(i / steps) < distance(best)) best = i / steps;
  for (let step = 0.5 / steps; step > 1e-6; step /= 2)
    best = [best, Math.max(0, best - step), Math.min(1, best + step)].reduce((a, b) => (distance(b) < distance(a) ? b : a));
  return best;
}

function findSegment(shape: ShapeElement, index: number) {
  const paths = readPaths(shape);
  const found = segmentsOf(paths)[index];
  if (!found) throw invalidVertex();
  const { place } = found;
  const subpaths = paths[place.path]!;
  return {
    ...found,
    /** Stores the path with other segments in the place of this one. */
    replace: (segments: readonly Segment[], chosen?: PathPoint) =>
      writePath(
        shape,
        place.path,
        subpaths.map((subpath, i) =>
          i === place.subpath ? { ...subpath, segments: subpath.segments.toSpliced(place.segment, 1, ...segments) } : subpath,
        ),
        chosen,
      ),
  };
}

/** Puts a point on a line or a curve where it is nearest to a place, or in its middle. The outline stays as it is. */
export function addCustomGeometryPoint(shape: ShapeElement, segment: number, place?: Point): { operations: Operation[]; vertex: number } {
  const { segment: own, replace } = findSegment(shape, segment);
  // Away from the ends, where the new point would lie on another one.
  const t = place ? Math.max(0.02, Math.min(0.98, nearest(own, place))) : 0.5;
  const { kind, from, controls, to, closing } = own;
  const middle: PathPoint = pointAt(own, t);
  const [a, b] = [[] as Point[], [] as Point[]];
  let points: Point[] = [from, ...controls, to];
  while (points.length > 2) {
    points = points.slice(1).map((p, i) => between(points[i]!, p, t));
    a.push(points[0]!);
    b.unshift(points.at(-1)!);
  }
  const { operations, vertex } = replace(
    [
      { kind, from, controls: a, to: middle },
      { kind, from: middle, controls: b, to, ...(closing && { closing }) },
    ],
    middle,
  );
  return { operations, vertex: vertex! };
}

/**
 * Bends a line or a curve, so that the part of it that is nearest to a place, or its middle, moves by this much. Its ends
 * stay.
 */
export function bendCustomGeometrySegment(shape: ShapeElement, segment: number, by: Point, place?: Point): Operation[] {
  if (!Number.isFinite(by.x) || !Number.isFinite(by.y)) throw invalidVertex();
  if (!by.x && !by.y) return [];
  const { segment: own, replace } = findSegment(shape, segment);
  const { from, controls, to } = own;
  // Near an end, a small move would throw the control points far away.
  const t = place ? Math.max(0.15, Math.min(0.85, nearest(own, place))) : 0.5;
  const move = (p: PathPoint, share: number): PathPoint => ({ x: p.x + by.x * share, y: p.y + by.y * share, was: p });
  if (own.kind === "quad") return replace([{ kind: "quad", from, controls: [move(controls[0]!, 1 / (2 * t * (1 - t)))], to }]).operations;
  const [first, second] = own.kind === "cubic" ? controls : [between(from, to, 1 / 3), between(from, to, 2 / 3)];
  // The control point that is nearer to the place moves more.
  const share = t * t * (3 - 2 * t);
  return replace([
    {
      kind: "cubic",
      from,
      controls: [move(first!, (1 - share) / (3 * t * (1 - t) ** 2)), move(second!, share / (3 * t ** 2 * (1 - t)))],
      to,
    },
  ]).operations;
}

/** Makes a curve a line between its ends. A line stays as it is. */
export function straightenCustomGeometrySegment(shape: ShapeElement, segment: number): Operation[] {
  const { segment: own, replace } = findSegment(shape, segment);
  return own.controls.length ? replace([{ kind: "line", from: own.from, controls: [], to: own.to }]).operations : [];
}

/** One line or curve in the place of two that meet in a point. It leaves and arrives in the directions that they had. */
function merged(a: Segment, b: Segment): Segment {
  const { from } = a,
    { to } = b;
  if (a.kind === "arc" || b.kind === "arc" || !(a.controls.length + b.controls.length)) return { kind: "line", from, controls: [], to };
  const cubic = ({ from, controls, to }: Segment): readonly PathPoint[] =>
    controls.length === 1
      ? [between(from, controls[0]!, 2 / 3), between(to, controls[0]!, 2 / 3)]
      : controls.length
        ? controls
        : [from, to];
  return { kind: "cubic", from, controls: [cubic(a)[0]!, cubic(b)[1]!], to };
}

/**
 * Takes a point off the outline and joins what it connected. Returns undefined for a control point, and when the path has
 * no point to spare: an open one needs two and a closed one three.
 */
export function removeCustomGeometryPoint(shape: ShapeElement, index: number): Operation[] | undefined {
  const vertex = customGeometryVertices(shape)[index];
  if (!vertex) throw invalidVertex();
  const subpaths = readPaths(shape)[vertex.path]!;
  for (const [i, subpath] of subpaths.entries()) {
    const { closed, segments } = subpath;
    const starts = subpath.start.vertex === index || (isJoined(subpath) && segments.at(-1)!.to.vertex === index);
    const at = segments.findIndex(({ to }) => to.vertex === index);
    if (!starts && at < 0) continue;
    if (closed ? segments.length <= 3 : segments.length <= 1) return undefined;
    let next: Subpath;
    if (starts && closed) {
      const { to: start } = segments[0]!;
      const last = { ...merged(segments.at(-1)!, segments[0]!), to: start };
      next = { ...subpath, start, segments: [...segments.slice(1, -1), { ...last, ...(last.kind === "line" && { closing: true }) }] };
    } else if (starts) next = { ...subpath, start: segments[0]!.to, segments: segments.slice(1) };
    else if (at === segments.length - 1) next = { ...subpath, segments: segments.slice(0, -1) };
    else {
      const joint = merged(segments[at]!, segments[at + 1]!);
      const closing = segments[at + 1]!.closing && joint.kind === "line";
      next = { ...subpath, segments: segments.toSpliced(at, 2, { ...joint, ...(closing && { closing }) }) };
    }
    return writePath(shape, vertex.path, subpaths.with(i, next)).operations;
  }
  return undefined;
}
