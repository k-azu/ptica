import { locateElement, OperationError } from "./apply.ts";
import type { Deck } from "./drawing-view.ts";
import { type Rect, visualBounds } from "./geometry.ts";
import { findSurface } from "./surface.ts";

export interface SnapGuide {
  axis: "x" | "y";
  position: number;
}
/** One of the equal distances between elements in a row or a column, along an axis. */
export interface EqualGap {
  axis: "x" | "y";
  from: number;
  to: number;
  /** Where to draw the distance on the other axis: the middle of what the two elements have in common. */
  at: number;
}

/** Moves a coordinate to the grid, which starts in the middle of the slide, as the rulers do. */
export function snapToGrid(value: number, center: number, spacing: number): number {
  return Math.round(center + Math.round((value - center) / spacing) * spacing);
}

const SIZE = { x: "cx", y: "cy" } as const;
const OTHER = { x: "y", y: "x" } as const;
type Axis = keyof typeof SIZE;
const end = (box: Rect, axis: Axis) => box[axis] + box[SIZE[axis]];

/**
 * Moves a point on a slide, such as a corner of a frame that is drawn, to the nearest edge or center of an element or of
 * the slide on each axis.
 */
export function snapPoint(
  deck: Deck,
  slideId: string,
  point: { readonly x: number; readonly y: number },
  tolerance: number,
): { x: number; y: number; guides: SnapGuide[] } {
  const targets: Rect[] = [{ x: 0, y: 0, ...deck.slideSize }, ...(findSurface(deck, slideId)?.elements ?? []).map(visualBounds)];
  const guides: SnapGuide[] = [];
  const snap = (axis: Axis): number => {
    const positions = targets.flatMap((target) => [0, 0.5, 1].map((edge) => Math.round(target[axis] + target[SIZE[axis]] * edge)));
    const distance = (position: number) => Math.abs(position - point[axis]);
    const nearest = positions.reduce((a, b) => (distance(b) < distance(a) ? b : a));
    if (distance(nearest) > tolerance) return point[axis];
    guides.push({ axis, position: nearest });
    return nearest;
  };
  return { x: snap("x"), y: snap("y"), guides };
}

/**
 * The boxes in a row or a column with a box, in their order along the axis: those that share some of the other axis with
 * it and lie on either side of it. What is behind it or in front of it, such as a background, is not in the row. Up to
 * `slack` of the box may overlap.
 */
function lineUp(box: Rect, boxes: readonly Rect[], axis: Axis, slack: number): Rect[] {
  const other = OTHER[axis];
  return boxes
    .filter((b) => b[other] < end(box, other) && end(b, other) > box[other])
    .filter((b) => end(b, axis) <= box[axis] + slack || b[axis] >= end(box, axis) - slack)
    .sort((a, b) => a[axis] - b[axis]);
}

/** The distances between neighbors in a row or a column. Those that touch or overlap have none. */
function gapsIn(row: readonly Rect[], axis: Axis): { gap: EqualGap; size: number }[] {
  const other = OTHER[axis];
  return row.slice(1).flatMap((next, i) => {
    const before = row[i]!,
      from = end(before, axis),
      to = next[axis];
    if (to - from <= 1) return [];
    const at = Math.round((Math.max(before[other], next[other]) + Math.min(end(before, other), end(next, other))) / 2);
    return [{ gap: { axis, from: Math.round(from), to: Math.round(to), at }, size: to - from }];
  });
}

/**
 * Corrects the displacement of elements that move as one on their slide, so that the edges or the center of the box
 * around them meet those of another element or of the slide, or so that they stand at equal distances from the elements
 * beside them. With `copies`, the elements stay and their copies move, so that they are also places to meet.
 */
export function snapMove(
  deck: Deck,
  ids: readonly string[],
  dx: number,
  dy: number,
  tolerance: number,
  copies = false,
): { dx: number; dy: number; guides: SnapGuide[]; gaps: EqualGap[] } {
  if (![dx, dy, tolerance].every(Number.isFinite) || tolerance < 0)
    throw new OperationError("invalid-snap", "Supply a finite displacement and a nonnegative tolerance.");
  const selected = [...new Set(ids)].map((id) => locateElement(deck, id));
  const first = selected[0];
  if (!first || selected.some((loc) => !loc || loc.parentId !== null || loc.surface !== first.surface))
    throw new OperationError("invalid-target", "Select top-level elements on the same slide.");
  const moving = selected.map((loc) => visualBounds(loc!.element));
  const x = Math.min(...moving.map((b) => b.x)),
    y = Math.min(...moving.map((b) => b.y));
  const box = { x, y, cx: Math.max(...moving.map((b) => end(b, "x"))) - x, cy: Math.max(...moving.map((b) => end(b, "y"))) - y };
  const dragged = new Set(copies ? [] : ids);
  const others = first.surface.elements.filter((e) => !dragged.has(e.id)).map(visualBounds);
  const targets: Rect[] = [{ x: 0, y: 0, ...deck.slideSize }, ...others];
  const wanted = { ...box, x: box.x + dx, y: box.y + dy };

  /** The nearest edge or center that the box can meet from a place on the axis. */
  const nearestEdge = (at: number, axis: Axis): { move: number; position: number } | undefined => {
    let nearest: { move: number; position: number } | undefined;
    for (const target of targets)
      for (const edge of [0, 0.5, 1])
        for (const anchor of [0, 0.5, 1]) {
          const position = target[axis] + target[SIZE[axis]] * edge;
          const move = position - (at + box[SIZE[axis]] * anchor);
          if (Math.abs(move) <= tolerance && Math.abs(move) < Math.abs(nearest?.move ?? Infinity)) nearest = { move, position };
        }
    return nearest;
  };
  /** The nearest place between two neighbors, or as far from one as the others in the row are from each other. */
  const nearestGap = (axis: Axis): number | undefined => {
    const row = lineUp(wanted, others, axis, tolerance),
      size = box[SIZE[axis]];
    const before = row.findLast((b) => end(b, axis) <= wanted[axis] + tolerance),
      after = row.find((b) => b[axis] >= wanted[axis] + size - tolerance);
    const places = gapsIn(row, axis).flatMap((gap) => [
      ...(before ? [end(before, axis) + gap.size] : []),
      ...(after ? [after[axis] - gap.size - size] : []),
    ]);
    if (before && after && after[axis] - end(before, axis) > size) places.push((end(before, axis) + after[axis] - size) / 2);
    const moves = places.map((place) => place - wanted[axis]).filter((move) => Math.abs(move) <= tolerance);
    return moves.length ? moves.reduce((a, b) => (Math.abs(b) < Math.abs(a) ? b : a)) : undefined;
  };

  const guides: SnapGuide[] = [];
  const snap = (axis: Axis, delta: number): number => {
    const edge = nearestEdge(wanted[axis], axis),
      gap = nearestGap(axis);
    const move = gap !== undefined && Math.abs(gap) < Math.abs(edge?.move ?? Infinity) ? gap : (edge?.move ?? 0);
    if (edge && Math.abs(edge.move - move) <= 1) guides.push({ axis, position: Math.round(edge.position) });
    return Math.round(delta + move);
  };
  const snapped = { dx: snap("x", dx), dy: snap("y", dy) };

  // Show every distance that is now the same as the one on a side of the box, whether it or an edge moved the box there.
  const placed = { ...box, x: box.x + snapped.dx, y: box.y + snapped.dy };
  const gaps = (["x", "y"] as const).flatMap((axis) => {
    const row = gapsIn(
      [...lineUp(placed, others, axis, 1), placed].sort((a, b) => a[axis] - b[axis]),
      axis,
    );
    const own = row.filter(({ gap }) =>
      [Math.round(placed[axis]), Math.round(end(placed, axis))].some((n) => n === gap.from || n === gap.to),
    );
    return own
      .map(({ size }) => row.filter((other) => Math.abs(other.size - size) <= 2))
      .filter((equal) => equal.length > 1)
      .slice(0, 1)
      .flatMap((equal) => equal.map(({ gap }) => gap));
  });
  return { ...snapped, guides, gaps };
}
