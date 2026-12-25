import type { Rect } from "@ptica/core/engine";
import type { Size } from "./new-thing.ts";

/** How finely the slide is searched, as parts of its shorter side. */
const STEPS = 40;
/** What a thing that may get smaller tries, from its own size on. */
const SCALES = [1, 0.8, 0.65, 0.5];

/**
 * Where a new thing goes so that it does not cover the others: the place nearest to the middle of the slide that is free,
 * with some room around it. A thing that `shrinks` gets smaller, down to half of its size, when only a smaller place is
 * free. When the slide has no such place, it goes where it covers the least.
 */
export function freePlace(size: Size, others: readonly Rect[], slide: Size, shrinks: boolean): Rect {
  const step = Math.min(slide.cx, slide.cy) / STEPS;
  // The room is on both sides, which also gives a horizontal line a height to be covered.
  const taken = others.map((box) => grow(box, step / 4));
  const best = (scale: number): Rect & { covered: number } => {
    const cx = Math.round(size.cx * scale),
      cy = Math.round(size.cy * scale);
    // From the middle on, so that things of the same size stand at even distances.
    const along = (free: number) => {
      const middle = free / 2;
      const places = [middle];
      for (let by = step; by < middle; by += step) places.push(middle + by, middle - by);
      return [...places, 0, free];
    };
    let found = { x: 0, y: 0, cx, cy, covered: Infinity },
      away = Infinity;
    for (const y of along(slide.cy - cy))
      for (const x of along(slide.cx - cx)) {
        const box = { x, y, cx, cy };
        const covered = taken.reduce((sum, other) => sum + overlap(grow(box, step / 4), other), 0);
        const distance = Math.hypot(x - (slide.cx - cx) / 2, y - (slide.cy - cy) / 2);
        if (covered > found.covered || (covered === found.covered && distance >= away)) continue;
        found = { ...box, x: Math.round(x), y: Math.round(y), covered };
        away = distance;
      }
    return found;
  };
  const whole = best(1);
  const free =
    whole.covered && shrinks
      ? SCALES.slice(1)
          .map(best)
          .find(({ covered }) => !covered)
      : undefined;
  const { covered: _, ...place } = free ?? whole;
  return place;
}

const grow = ({ x, y, cx, cy }: Rect, by: number): Rect => ({ x: x - by, y: y - by, cx: cx + 2 * by, cy: cy + 2 * by });

function overlap(a: Rect, b: Rect): number {
  const width = Math.min(a.x + a.cx, b.x + b.cx) - Math.max(a.x, b.x),
    height = Math.min(a.y + a.cy, b.y + b.cy) - Math.max(a.y, b.y);
  return width > 0 && height > 0 ? width * height : 0;
}
