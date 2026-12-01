import { describe, expect, it } from "vitest";
import { createFrame, createGroup, createShape, degrees, groupFrame, visualBounds } from "./index.ts";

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
