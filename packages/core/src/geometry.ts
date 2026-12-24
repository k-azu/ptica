import { normalizeAngle } from "@ptica/drawingml";
import type { Frame, SlideElement } from "./drawing-view.ts";

export { normalizeAngle };

/** 回転を含まない、軸に平行な矩形。 */
export interface Rect {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

/** A point or a vector, in EMU. */
interface Point {
  x: number;
  y: number;
}

/** An angle in 1/60000 degree, in radians. */
export function angleRadians(rot: number): number {
  return (rot / 60000) * (Math.PI / 180);
}

/** Turns a vector along a frame's own axes into its parent's axes. The frame flips first, then rotates clockwise. */
export function frameVectorToParent(f: Pick<Frame, "rot" | "flipH" | "flipV">, v: Point): Point {
  const rad = angleRadians(f.rot),
    x = v.x * (f.flipH ? -1 : 1),
    y = v.y * (f.flipV ? -1 : 1);
  return { x: x * Math.cos(rad) - y * Math.sin(rad), y: x * Math.sin(rad) + y * Math.cos(rad) };
}

/** Turns a vector along a frame's parent's axes into the frame's own axes, undoing frameVectorToParent. */
export function parentVectorToFrame(f: Pick<Frame, "rot" | "flipH" | "flipV">, v: Point): Point {
  const rad = angleRadians(f.rot);
  return {
    x: (v.x * Math.cos(rad) + v.y * Math.sin(rad)) * (f.flipH ? -1 : 1),
    y: (-v.x * Math.sin(rad) + v.y * Math.cos(rad)) * (f.flipV ? -1 : 1),
  };
}

/**
 * Maps a point in a frame's local coordinates to its parent's. Local coordinates start at the frame's top-left corner,
 * before the frame flips and rotates about its center.
 */
export function framePointToParent(f: Frame, p: Point): Point {
  const rad = angleRadians(f.rot),
    x = (p.x - f.cx / 2) * (f.flipH ? -1 : 1),
    y = (p.y - f.cy / 2) * (f.flipV ? -1 : 1);
  return { x: f.x + f.cx / 2 + x * Math.cos(rad) - y * Math.sin(rad), y: f.y + f.cy / 2 + x * Math.sin(rad) + y * Math.cos(rad) };
}

/** Maps a point in a frame's parent's coordinates to the frame's local coordinates, undoing framePointToParent. */
export function parentPointToFrame(f: Frame, p: Point): Point {
  const v = parentVectorToFrame(f, { x: p.x - f.x - f.cx / 2, y: p.y - f.y - f.cy / 2 });
  return { x: f.cx / 2 + v.x, y: f.cy / 2 + v.y };
}

/** Places a rectangle given in a frame's local coordinates in the parent, flipped and rotated like the frame. */
export function localRectFrame(f: Frame, r: Rect): Frame {
  const center = framePointToParent(f, { x: r.x + r.cx / 2, y: r.y + r.cy / 2 });
  return { ...f, x: Math.round(center.x - r.cx / 2), y: Math.round(center.y - r.cy / 2), cx: r.cx, cy: r.cy };
}

/**
 * Places the frame of a group's child in the coordinates around the group, flipped and rotated as it looks there. The
 * children of a group use the coordinates around the group from before the group flips and rotates. Does not round.
 */
export function childFrameToParent(group: Frame, child: Frame): Frame {
  const center = framePointToParent(group, { x: child.x - group.x + child.cx / 2, y: child.y - group.y + child.cy / 2 });
  return {
    x: center.x - child.cx / 2,
    y: center.y - child.cy / 2,
    cx: child.cx,
    cy: child.cy,
    rot: normalizeAngle(group.rot + (group.flipH !== group.flipV ? -child.rot : child.rot)),
    flipH: group.flipH !== child.flipH,
    flipV: group.flipV !== child.flipV,
  };
}

/** 回転・反転を適用する前の矩形（frame の位置と大きさ）。要素はこの矩形の中心を軸に回転する。 */
export function localBounds(el: SlideElement): Rect {
  return { x: el.frame.x, y: el.frame.y, cx: el.frame.cx, cy: el.frame.cy };
}

/** 回転・反転後の要素の枠の外接矩形。グループは子の枠から求め、値は最後に整数に丸める。 */
export function visualBounds(el: SlideElement): Rect {
  const points = visualPoints(el);
  if (!points.length) return { x: 0, y: 0, cx: 0, cy: 0 };
  const x = Math.round(Math.min(...points.map((p) => p.x))) + 0;
  const y = Math.round(Math.min(...points.map((p) => p.y))) + 0;
  const right = Math.round(Math.max(...points.map((p) => p.x)));
  const bottom = Math.round(Math.max(...points.map((p) => p.y)));
  return { x, y, cx: right - x, cy: bottom - y };
}

/** グループの子の見た目の外接矩形を合わせたもの（グループを作るとき・子に合わせ直すときに使う）。 */
export function childrenBounds(el: Extract<SlideElement, { type: "group" }>): Rect {
  return union(el.children.map(visualBounds));
}

/**
 * The rectangle around what an element shows, turned like the element: its frame, or the box around the children of a
 * group, which can move out of the frame of the group.
 */
export function contentFrame(el: SlideElement): Frame {
  if (el.type !== "group") return el.frame;
  const box = childrenBounds(el);
  return localRectFrame(el.frame, { ...box, x: box.x - el.frame.x, y: box.y - el.frame.y });
}

/** グループの frame。 */
export function groupFrame(el: Extract<SlideElement, { type: "group" }>): Frame {
  return el.frame;
}

function visualPoints(el: SlideElement): Point[] {
  const f = el.frame;
  // Transform the corners themselves. A bounding box at each level would grow by its empty space at every nested rotation.
  const local =
    el.type === "group"
      ? el.children.flatMap(visualPoints).map((p) => ({ x: p.x - f.x, y: p.y - f.y }))
      : [
          { x: 0, y: 0 },
          { x: f.cx, y: 0 },
          { x: f.cx, y: f.cy },
          { x: 0, y: f.cy },
        ];
  return local.map((p) => framePointToParent(f, p));
}

function union(rects: Rect[]): Rect {
  if (rects.length === 0) return { x: 0, y: 0, cx: 0, cy: 0 };
  const x = Math.min(...rects.map((r) => r.x));
  const y = Math.min(...rects.map((r) => r.y));
  const right = Math.max(...rects.map((r) => r.x + r.cx));
  const bottom = Math.max(...rects.map((r) => r.y + r.cy));
  return { x, y, cx: right - x, cy: bottom - y };
}
