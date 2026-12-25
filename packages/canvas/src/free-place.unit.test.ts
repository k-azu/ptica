import { describe, expect, it } from "vitest";
import { freePlace } from "./free-place.ts";

const SLIDE = { cx: 1600, cy: 900 };
type Box = ReturnType<typeof freePlace>;
const covers = (a: Box, b: Box) => a.x < b.x + b.cx && b.x < a.x + a.cx && a.y < b.y + b.cy && b.y < a.y + a.cy;
const onSlide = ({ x, y, cx, cy }: Box) => x >= 0 && y >= 0 && x + cx <= SLIDE.cx && y + cy <= SLIDE.cy;

/** Puts things of a size on an empty slide one after another. */
function inARow(size: { cx: number; cy: number }, count: number): Box[] {
  const placed: Box[] = [];
  for (let i = 0; i < count; i++) placed.push(freePlace(size, placed, SLIDE, false));
  return placed;
}

describe("freePlace", () => {
  it("puts the first thing in the middle of the slide", () => {
    expect(freePlace({ cx: 400, cy: 200 }, [], SLIDE, false)).toEqual({ x: 600, y: 350, cx: 400, cy: 200 });
  });

  it("puts things in a row on the slide without covering one another", () => {
    const placed = inARow({ cx: 320, cy: 180 }, 9);
    expect(placed.every(onSlide)).toBe(true);
    for (const [index, box] of placed.entries()) expect(placed.slice(index + 1).filter((other) => covers(box, other))).toEqual([]);
  });

  it("keeps some room between two things", () => {
    const [first, second] = inARow({ cx: 320, cy: 180 }, 2) as [Box, Box];
    const gap = Math.max(Math.abs(second.y - first.y) - 180, Math.abs(second.x - first.x) - 320);
    expect(gap).toBeGreaterThan(8);
    expect(gap).toBeLessThan(60);
  });

  it("does not put a horizontal line on another one, or across a shape", () => {
    const lines = inARow({ cx: 320, cy: 0 }, 5);
    expect(new Set(lines.map(({ x, y }) => `${x} ${y}`)).size).toBe(5);
    const shape = { x: 600, y: 350, cx: 400, cy: 200 };
    const line = freePlace({ cx: 320, cy: 0 }, [shape], SLIDE, false);
    expect(line.y <= 350 || line.y >= 550 || line.x + 320 <= 600 || line.x >= 1000).toBe(true);
  });

  it("makes a thing smaller only when its own size has no free place", () => {
    const left = { x: 0, y: 0, cx: 1000, cy: 900 };
    expect(freePlace({ cx: 500, cy: 400 }, [left], SLIDE, true)).toMatchObject({ cx: 500, cy: 400 });
    const smaller = freePlace({ cx: 800, cy: 400 }, [left], SLIDE, true);
    expect(smaller).toMatchObject({ cx: 520, cy: 260 });
    expect(covers(smaller, left)).toBe(false);
  });

  it("goes where it covers the least when the slide is full", () => {
    const left = { x: 0, y: 0, cx: 1300, cy: 900 };
    const place = freePlace({ cx: 800, cy: 400 }, [left], SLIDE, false);
    expect(place).toMatchObject({ x: 800, cx: 800, cy: 400 });
    expect(onSlide(place)).toBe(true);
  });
});
