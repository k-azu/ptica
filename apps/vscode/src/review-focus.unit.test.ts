import { expect, it } from "vitest";
import { clampZoom, FIT_MARGIN, fitZoom, MAX_ZOOM, MIN_ZOOM, stepZoom, unionRect } from "./review-focus.ts";

it("steps through the zoom levels and stops at either end", () => {
  expect(stepZoom(1, 1)).toBe(1.5);
  expect(stepZoom(1, -1)).toBe(0.75);
  // A zoom between levels moves to the nearest level in that direction.
  expect(stepZoom(1.2, 1)).toBe(1.5);
  expect(stepZoom(1.2, -1)).toBe(1);
  expect(stepZoom(4, 1)).toBe(4);
  expect(stepZoom(0.25, -1)).toBe(0.25);
  expect(stepZoom(0.1, 1)).toBe(0.25);
});

it("fits content in the view within the zoom range", () => {
  const slide = { width: 960, height: 540 };
  expect(fitZoom({ width: 1008, height: 2000 }, slide, FIT_MARGIN)).toBe(1);
  expect(fitZoom({ width: 2000, height: 318 }, slide, FIT_MARGIN)).toBeCloseTo(0.5);
  expect(fitZoom({ width: 100_000, height: 100_000 }, slide, FIT_MARGIN)).toBe(MAX_ZOOM);
  expect(fitZoom({ width: 0, height: 0 }, slide, FIT_MARGIN)).toBe(MIN_ZOOM);
  // Content without size zooms to the largest level.
  expect(fitZoom({ width: 1000, height: 1000 }, { width: 0, height: 0 }, 500)).toBe(MAX_ZOOM);
  expect(clampZoom(Number.POSITIVE_INFINITY)).toBe(MAX_ZOOM);
});

it("unites rectangles within the slide", () => {
  const slide = { width: 960, height: 540 };
  expect(
    unionRect(
      [
        { x: 10, y: 20, width: 30, height: 40 },
        { x: 100, y: 5, width: 10, height: 10 },
      ],
      slide,
    ),
  ).toEqual({ x: 10, y: 5, width: 100, height: 55 });
  expect(unionRect([{ x: -50, y: 500, width: 100, height: 100 }], slide)).toEqual({ x: 0, y: 500, width: 50, height: 40 });
  expect(unionRect([{ x: 1000, y: 0, width: 10, height: 10 }], slide)).toBeNull();
  expect(unionRect([], slide)).toBeNull();
});
