import { locateElement, OperationError } from "./apply.ts";
import type { Deck, Frame } from "./drawing-view.ts";
import { frameVectorToParent, parentVectorToFrame, visualBounds } from "./geometry.ts";
import { directionSigns, type ResizeDirection, resizeFrame, resizeHandlePoint } from "./resize-frame.ts";
import { selectionFrame } from "./selection-transform.ts";
import type { SnapGuide } from "./snapping.ts";

/**
 * Corrects the displacement of an edge or corner of the frame of elements on a slide, along the frame's own axes, so that
 * it meets another element or the slide. With `keepRatio`, and for images, groups and several elements, the frame keeps
 * its ratio.
 */
export function snapResize(
  deck: Deck,
  ids: readonly string[],
  direction: ResizeDirection,
  dx: number,
  dy: number,
  tolerance: number,
  keepRatio = false,
): { dx: number; dy: number; guides: SnapGuide[] } {
  if (!/^(nw|n|ne|e|se|s|sw|w)$/.test(direction) || ![dx, dy, tolerance].every(Number.isFinite) || tolerance < 0)
    throw new OperationError("invalid-snap", "Supply an edge or corner, finite displacement, and a nonnegative tolerance.");
  const loc = locateElement(deck, ids[0] ?? "");
  if (!loc || loc.parentId !== null) throw new OperationError("invalid-target", "Select top-level slide elements.");
  const f = selectionFrame(deck, ids),
    { x: sx, y: sy } = directionSigns(direction);
  const whole = ids.length > 1 || loc.element.type === "image" || loc.element.type === "group",
    proportional = keepRatio || whole;
  if (whole && (!sx || !sy)) throw new OperationError("invalid-target", "Select a corner for images, groups and several elements.");
  if (proportional && f.cx <= 0 && f.cy <= 0)
    throw new OperationError("invalid-target", "Cannot proportionally resize an element with zero dimensions.");
  const resize = (x: number, y: number): Frame => resizeFrame(f, direction, x, y, proportional);
  const raw = resize(dx, dy),
    point = resizeHandlePoint(raw, direction);
  const targets = [
    { x: 0, y: 0, ...deck.slideSize },
    ...deck.slides[loc.slideIndex]!.elements.filter((e) => !ids.includes(e.id)).map(visualBounds),
  ];
  const positions = (axis: "x" | "y") =>
    targets.flatMap((b) => [0, 0.5, 1].map((n) => Math.round(b[axis] + n * b[axis === "x" ? "cx" : "cy"])));
  const guides: SnapGuide[] = [];
  let correction = { x: 0, y: 0 };
  if (sx && sy && !proportional) {
    for (const axis of ["x", "y"] as const) {
      let distance = Infinity;
      let chosen: SnapGuide | undefined;
      for (const position of positions(axis)) {
        const delta = position - point[axis];
        if (Math.abs(delta) <= tolerance && Math.abs(delta) < distance) {
          distance = Math.abs(delta);
          correction[axis] = delta;
          chosen = { axis, position };
        }
      }
      if (chosen) guides.push(chosen);
    }
  } else {
    // 辺は法線上、比例拡縮は対角線上しか動けない。ガイドまでの実際の移動距離で候補を選ぶ。
    const vector = frameVectorToParent(f, { x: proportional ? sx * f.cx : sx, y: proportional ? sy * f.cy : sy });
    const length = Math.hypot(vector.x, vector.y);
    let distance = Infinity;
    let chosen: SnapGuide | undefined;
    for (const axis of ["x", "y"] as const) {
      if (Math.abs(vector[axis]) < length * 1e-10) continue;
      for (const position of positions(axis)) {
        const factor = (position - point[axis]) / vector[axis];
        const travel = Math.abs(factor) * length;
        if (travel <= tolerance && travel < distance) {
          distance = travel;
          correction = { x: vector.x * factor, y: vector.y * factor };
          chosen = { axis, position };
        }
      }
    }
    if (chosen) guides.push(chosen);
  }
  if (!guides.length) return { dx, dy, guides: [] };
  const local = parentVectorToFrame(f, correction);
  const x = sx * (raw.cx - f.cx) + local.x;
  const y = sy * (raw.cy - f.cy) + local.y;
  const final = resizeHandlePoint(resize(x, y), direction);
  // 最小寸法や整数丸めで届かなかった線は、吸着したと表示しない。
  const matched = guides.filter((g) => Math.abs(final[g.axis] - g.position) <= 1);
  return matched.length ? { dx: x, dy: y, guides: matched } : { dx, dy, guides: [] };
}
