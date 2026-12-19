import { createFrame, insertionFrame, points } from "@ptica/core/app-api";
import { expect, it } from "vitest";

const wide = { cx: points(960), cy: points(540) };

it("fills the slide inset by a tenth when there is no aspect ratio", () => {
  expect(insertionFrame(wide)).toEqual(createFrame(points(96), points(54), points(768), points(432)));
});

it("fits a wider ratio to the width and centers it vertically", () => {
  expect(insertionFrame(wide, 4)).toEqual(createFrame(points(96), points(174), points(768), points(192)));
});

it("fits a narrower ratio to the height and centers it horizontally", () => {
  expect(insertionFrame(wide, 1)).toEqual(createFrame(points(264), points(54), points(432), points(432)));
});

it("returns integer EMU inside the slide", () => {
  const frame = insertionFrame({ cx: 12192001, cy: 6858001 }, 1.6);
  for (const value of [frame.x, frame.y, frame.cx, frame.cy]) expect(Number.isInteger(value)).toBe(true);
  expect(frame.cx / frame.cy).toBeCloseTo(1.6, 5);
  expect(frame.x + frame.cx).toBeLessThanOrEqual(12192001);
  expect(frame.y + frame.cy).toBeLessThanOrEqual(6858001);
});
