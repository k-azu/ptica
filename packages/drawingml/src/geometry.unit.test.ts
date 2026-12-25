import { expect, it } from "vitest";
import { connectorPoints, isPresetGeometry, PRESET_NAMES, presetOutline, routePath } from "./geometry.ts";

it("accepts only the 187 preset geometries", () => {
  expect(PRESET_NAMES).toHaveLength(187);
  expect(new Set(PRESET_NAMES).size).toBe(187);
  expect(isPresetGeometry("triangle")).toBe(true);
  expect(isPresetGeometry("toString")).toBe(false);
  expect(isPresetGeometry("custom")).toBe(false);
});
it.each(PRESET_NAMES)("evaluates %s to finite paths when tall, wide or of zero size", (name) => {
  for (const [w, h] of [
    [200, 100],
    [100, 200],
    [100, 100],
    [0, 0],
    [100, 0],
    [0, 100],
  ] as const) {
    for (const adjustments of [{}, { adj: 25000, adj1: 10000, adj2: 75000 }]) {
      const result = presetOutline(name, w, h, adjustments);
      expect(result.paths.length).toBeGreaterThan(0);
      expect(JSON.stringify(result)).not.toMatch(/NaN|Infinity|null/u);
      for (const p of result.paths) expect(p.d).toMatch(/^M /u);
    }
  }
});
it("derives the outlines of a rectangle, a triangle and an ellipse from the preset coordinates", () => {
  expect(presetOutline("rect", 200, 100).paths[0]!.d).toBe("M 0 0 L 200 0 L 200 100 L 0 100 Z");
  expect(presetOutline("triangle", 200, 100).paths[0]!.d).toBe("M 0 100 L 100 0 L 200 100 Z");
  expect(presetOutline("ellipse", 200, 100).paths[0]!.d).toBe(
    "M 0 50 A 100 50 0 0 1 100 0 A 100 50 0 0 1 200 50 A 100 50 0 0 1 100 100 A 100 50 0 0 1 0 50 Z",
  );
});
it("applies adjustments and keeps the fill of each path and its curves", () => {
  const normal = presetOutline("rightArrow", 200, 100),
    adjusted = presetOutline("rightArrow", 200, 100, { adj1: 25000, adj2: 25000 });
  expect(adjusted.paths).not.toEqual(normal.paths);
  expect(presetOutline("cube", 200, 100).paths.map((p) => p.fill)).toContain("darkenLess");
  expect(presetOutline("curvedConnector3", 200, 100).paths[0]!.d).toContain("C ");
  expect(presetOutline("donut", 200, 100).paths[0]!.d.match(/M /gu)).toHaveLength(2);
});
it("draws the lines of a chart shape after its fill, so that the fill does not hide them", () => {
  const paths = presetOutline("chartPlus", 200, 100).paths;
  expect(paths).toHaveLength(2);
  expect(paths[0]).toMatchObject({ fill: "norm", stroke: false });
  expect(paths[1]).toMatchObject({ fill: "none", stroke: true });
  expect(paths[1]!.d).toBe("M 100 0 L 100 100 M 0 50 L 200 50");
});
it.each([2, 3, 4, 5])("draws a curve through the corners of a route as curvedConnector%i does", (segments) => {
  const curve = `curvedConnector${segments}` as "curvedConnector3";
  for (const adjustments of [{}, { adj1: 25000, adj2: -40000, adj3: 130000 }]) {
    const corners = connectorPoints(curve, 2000, 1000, adjustments);
    expect(corners).toHaveLength(segments + 1);
    expect(routePath(corners, true)).toBe(presetOutline(curve, 2000, 1000, adjustments).paths[0]!.d);
    expect(routePath(corners, false)).toBe(
      presetOutline(curve.replace("curved", "bent") as typeof curve, 2000, 1000, adjustments).paths[0]!.d,
    );
  }
});
