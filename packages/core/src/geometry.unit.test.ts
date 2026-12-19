import {
  createFrame,
  createGroup,
  createShape,
  degrees,
  type Frame,
  framePointToParent,
  frameVectorToParent,
  groupFrame,
  normalizeAngle,
  parentPointToFrame,
  parentVectorToFrame,
  visualBounds,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

const rect = (id: string, x: number, y: number, cx: number, cy: number, rot = 0) =>
  createShape(id, "rect", { ...createFrame(x, y, cx, cy), rot });

describe("geometry", () => {
  it("returns the frame for unrotated shapes", () => {
    expect(visualBounds(rect("a", 10, 20, 100, 50))).toEqual({ x: 10, y: 20, cx: 100, cy: 50 });
  });

  it("swaps width and height at 90 degrees around the center", () => {
    expect(visualBounds(rect("a", 0, 0, 100, 50, degrees(90)))).toEqual({ x: 25, y: -25, cx: 50, cy: 100 });
  });

  it("computes a group's frame from the visual bounds of its children", () => {
    const group = createGroup("g", [rect("a", 0, 0, 100, 50), rect("b", 200, 0, 100, 50, degrees(90))], { rot: degrees(30) });
    expect(groupFrame(group)).toEqual({ x: 0, y: -25, cx: 275, cy: 100, rot: 1800000, flipH: false, flipV: false });
  });

  it("normalizes degrees into [0, 360)", () => {
    expect(degrees(-90)).toBe(degrees(270));
    expect(degrees(360)).toBe(0);
  });

  it("measures children independently of the group's fixed frame", () => {
    const group = createGroup("g", [rect("a", 0, 0, 100, 50)], { frame: createFrame(0, 0, 500, 100) });
    expect(visualBounds(group)).toEqual({ x: 0, y: 0, cx: 100, cy: 50 });
    group.children[0]!.frame.x = 600;
    expect(visualBounds(group)).toEqual({ x: 600, y: 0, cx: 100, cy: 50 });
    expect(groupFrame(group)).toEqual(createFrame(0, 0, 500, 100));
  });

  it("applies group flips before rotation around the fixed center", () => {
    const group = createGroup("g", [rect("a", 0, 0, 100, 50)], {
      frame: { ...createFrame(0, 0, 500, 100), rot: degrees(90), flipH: true },
    });
    expect(visualBounds(group)).toEqual({ x: 250, y: 200, cx: 50, cy: 100 });
  });

  it("composes nested transforms before computing the bounding box", () => {
    const child = rect("a", 0, 0, 100, 50, degrees(45));
    const inner = createGroup("inner", [child], { frame: { ...createFrame(0, 0, 100, 50), rot: degrees(315) } });
    const outer = createGroup("outer", [inner], { frame: { ...createFrame(0, 0, 100, 50), flipV: true } });
    expect(visualBounds(outer)).toEqual({ x: 0, y: 0, cx: 100, cy: 50 });
  });
});

describe("frame transforms", () => {
  const at = (angle: number, flipH = false, flipV = false): Frame => ({ ...createFrame(0, 0, 100, 50), rot: degrees(angle), flipH, flipV });
  const expectPoint = (actual: { x: number; y: number }, x: number, y: number) => {
    expect(actual.x).toBeCloseTo(x, 9);
    expect(actual.y).toBeCloseTo(y, 9);
  };
  const ORIENTATIONS = [0, 30, 90, 135, 270, 359.5].flatMap((angle) =>
    [
      [false, false],
      [true, false],
      [false, true],
      [true, true],
    ].map(([flipH, flipV]) => ({ ...createFrame(-3001, 7003, 120001, 50003), rot: degrees(angle), flipH: flipH!, flipV: flipV! })),
  );

  it("brings angles into [0, 21600000)", () => {
    expect(normalizeAngle(5400000)).toBe(5400000);
    expect(normalizeAngle(-1)).toBe(21599999);
    expect(normalizeAngle(21600000)).toBe(0);
    expect(normalizeAngle(2 * 21600000 + 5)).toBe(5);
    expect(Object.is(normalizeAngle(-21600000), 0)).toBe(true);
  });

  it("turns vectors clockwise after flipping them", () => {
    expectPoint(frameVectorToParent(at(90), { x: 1000, y: 0 }), 0, 1000);
    expectPoint(frameVectorToParent(at(90, true), { x: 1000, y: 0 }), 0, -1000);
    expectPoint(frameVectorToParent(at(0, false, true), { x: 0, y: 1000 }), 0, -1000);
    expectPoint(frameVectorToParent(at(180), { x: 3, y: 4 }), -3, -4);
  });

  it("maps local points through the frame's center", () => {
    expectPoint(framePointToParent(at(0), { x: 10, y: 20 }), 10, 20);
    expectPoint(framePointToParent(at(90), { x: 0, y: 0 }), 75, -25);
    expectPoint(framePointToParent(at(90, true), { x: 0, y: 0 }), 75, 75);
    expectPoint(framePointToParent(at(0, true, true), { x: 0, y: 0 }), 100, 50);
  });

  it("undoes each transform with its inverse", () => {
    const p = { x: 4001, y: -2003 };
    for (const frame of ORIENTATIONS) {
      expectPoint(parentVectorToFrame(frame, frameVectorToParent(frame, p)), p.x, p.y);
      expectPoint(frameVectorToParent(frame, parentVectorToFrame(frame, p)), p.x, p.y);
      expectPoint(parentPointToFrame(frame, framePointToParent(frame, p)), p.x, p.y);
      expectPoint(framePointToParent(frame, parentPointToFrame(frame, p)), p.x, p.y);
    }
  });
});
