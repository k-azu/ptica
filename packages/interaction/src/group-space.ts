import { type Deck, type Frame, locateElement } from "@ptica/core/engine";

type Point = { x: number; y: number };
/** 子の座標は親の回転前のスライド座標。グループの枠位置は平行移動として加えない。 */
export function groupPoint(frame: Frame, p: Point, inverse = false): Point {
  const cx = frame.x + frame.cx / 2,
    cy = frame.y + frame.cy / 2,
    r = (frame.rot * Math.PI) / 10800000;
  const cos = Math.cos(r),
    sin = Math.sin(r),
    x = p.x - cx,
    y = p.y - cy;
  if (inverse) return { x: cx + (x * cos + y * sin) * (frame.flipH ? -1 : 1), y: cy + (-x * sin + y * cos) * (frame.flipV ? -1 : 1) };
  const dx = x * (frame.flipH ? -1 : 1),
    dy = y * (frame.flipV ? -1 : 1);
  return { x: cx + dx * cos - dy * sin, y: cy + dx * sin + dy * cos };
}
export function groupToSlide(frames: readonly Frame[], point: Point): Point {
  let p = point;
  for (let i = frames.length - 1; i >= 0; i--) p = groupPoint(frames[i]!, p);
  return p;
}
export function elementParentSpace(deck: Deck, id: string) {
  const loc = locateElement(deck, id)!;
  const frames: Frame[] = [];
  const ancestorIds = new Set<string>();
  let elements = deck.slides[loc.slideIndex]!.elements;
  for (const index of loc.path.slice(0, -1)) {
    const parent = elements[index]!;
    if (parent.type !== "group") break;
    frames.push(parent.frame);
    ancestorIds.add(parent.id);
    elements = parent.children;
  }
  const fromSlide = (point: Point) => frames.reduce((p, f) => groupPoint(f, p, true), point);
  return {
    ancestorIds,
    toSlide: (point: Point) => groupToSlide(frames, point),
    fromSlide,
    vectorFromSlide: (point: Point) => {
      const origin = fromSlide({ x: 0, y: 0 }),
        end = fromSlide(point);
      return { x: end.x - origin.x, y: end.y - origin.y };
    },
  };
}
