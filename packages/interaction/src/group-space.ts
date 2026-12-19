import { type Deck, type Frame, framePointToParent, locateElement, parentPointToFrame } from "@ptica/core/engine";

type Point = { x: number; y: number };
/** A group's children use the slide's coordinates from before the group flips and rotates about its center. */
const childToParent = (group: Frame, p: Point): Point => framePointToParent(group, { x: p.x - group.x, y: p.y - group.y });
const parentToChild = (group: Frame, p: Point): Point => {
  const local = parentPointToFrame(group, p);
  return { x: local.x + group.x, y: local.y + group.y };
};
export function groupToSlide(frames: readonly Frame[], point: Point): Point {
  let p = point;
  for (let i = frames.length - 1; i >= 0; i--) p = childToParent(frames[i]!, p);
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
  const fromSlide = (point: Point) => frames.reduce((p, f) => parentToChild(f, p), point);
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
