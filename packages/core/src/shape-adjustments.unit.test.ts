import { PRESET_NAMES } from "@ptica/drawingml";
import { expect, it } from "vitest";
import type { ShapeElement } from "./drawing-view.ts";
import { createFrame, createShape } from "./factory.ts";
import { shapeAdjustmentValues } from "./preset-geometry.ts";
import { moveShapeAdjustment, setShapeAdjustments, shapeAdjustmentHandles } from "./shape-adjustments.ts";

const shape = (name: ShapeElement["geometry"]) => createShape("shape", name, createFrame(0, 0, 2000000, 1000000));
const adjusted = (s: ShapeElement, ops: ReturnType<typeof moveShapeAdjustment>): ShapeElement =>
  ({ ...s, ...(ops[0]?.type === "setElementProps" ? ops[0].props : {}) }) as ShapeElement;

it("一部だけ指定した円弧・矢印の調整を定義順に解決し、入力文書を変更しない", () => {
  const arc = { ...shape("blockArc"), adjustments: Object.freeze({ adj2: 18000000 }) };
  expect(Object.entries(shapeAdjustmentValues(arc))).toEqual([
    ["adj1", 10800000],
    ["adj2", 18000000],
    ["adj3", 25000],
  ]);
  expect(arc.adjustments).toEqual({ adj2: 18000000 });
  const arrow = { ...shape("rightArrow"), adjustments: { adj2: 0, adj1: 30000 } };
  expect(Object.entries(shapeAdjustmentValues(arrow))).toEqual([
    ["adj1", 30000],
    ["adj2", 0],
  ]);
  expect(shapeAdjustmentValues(shape("rect"))).toEqual({});
});
it("ハンドルのない内部調整値も解決し、未知の名前は解決結果に加えない", () => {
  const star = { ...shape("star5"), adjustments: { hf: 123456, unknown: 100 } };
  expect(shapeAdjustmentValues(star)).toEqual({ adj: 19098, hf: 123456, vf: 110557 });
  expect(star.adjustments).toEqual({ hf: 123456, unknown: 100 });
});
it("角丸の半径は短辺の0〜50%で、ドラッグ位置から整数の調整値を求める", () => {
  const s = shape("roundRect");
  expect(shapeAdjustmentHandles(s)).toMatchObject([{ x: 166670, y: 0, controls: [{ name: "adj", min: 0, max: 50000, value: 16667 }] }]);
  const result = adjusted(s, moveShapeAdjustment(s, 0, { x: 250000, y: 900000 }));
  expect(result.adjustments).toEqual({ adj: 25000 });
  expect(result.frame).toEqual(s.frame);
  expect(adjusted(s, moveShapeAdjustment(s, 0, { x: -100, y: 0 })).adjustments.adj).toBe(0);
  expect(adjusted(s, moveShapeAdjustment(s, 0, { x: 3000000, y: 0 })).adjustments.adj).toBe(50000);
});
it("矢印の2つの調整と吹き出しの先端の2軸を独立に扱う", () => {
  const arrow = shape("rightArrow"),
    tip = shape("wedgeRectCallout");
  const moved = adjusted(arrow, moveShapeAdjustment(arrow, 0, { x: 0, y: 350000 }));
  expect(moved.adjustments).toEqual({ adj1: 30000 });
  const xy = adjusted(tip, moveShapeAdjustment(tip, 0, { x: -400000, y: 1700000 }));
  const actual = shapeAdjustmentHandles(xy)[0]!;
  expect(actual.x).toBeCloseTo(-400000, 0);
  expect(actual.y).toBeCloseTo(1700000, 0);
});
it("円弧は0度をまたいで調整でき、半径0からもドラッグで広げられる", () => {
  const s = { ...shape("blockArc"), adjustments: { adj1: 0, adj2: 21500000, adj3: 50000 } };
  const target = shapeAdjustmentHandles({ ...s, adjustments: { adj1: 0, adj2: 600000, adj3: 25000 } })[1]!;
  const next = adjusted(s, moveShapeAdjustment(s, 1, target)),
    p = shapeAdjustmentHandles(next)[1]!;
  expect(Math.hypot(p.x - target.x, p.y - target.y)).toBeLessThan(100);
});
it("未知の調整・非有限値を拒否し、他の調整値を保持する", () => {
  const s = { ...shape("star5"), adjustments: { hf: 123456 } };
  const next = adjusted(s, setShapeAdjustments(s, { adj: 35000 }));
  expect(next.adjustments.hf).toBe(123456);
  expect(() => setShapeAdjustments(s, { unknown: 1 })).toThrow(expect.objectContaining({ code: "invalid-adjustment" }));
  expect(() => setShapeAdjustments(s, { adj: NaN })).toThrow(expect.objectContaining({ code: "invalid-adjustment" }));
  expect(() => moveShapeAdjustment(s, 99, { x: 0, y: 0 })).toThrow(expect.objectContaining({ code: "invalid-adjustment" }));
  expect(shapeAdjustmentHandles(shape("rect"))).toEqual([]);
});
it.each(PRESET_NAMES.filter((name) => shapeAdjustmentHandles(shape(name)).length))("%sの全ハンドルを標準の調整範囲内で動かせる", (name) => {
  const s = shape(name);
  for (const h of shapeAdjustmentHandles(s))
    for (const fraction of [0.25, 0.75]) {
      const values = Object.fromEntries(
        h.controls.map((c) => [
          c.name,
          Math.round(Math.max(c.min, Math.min(c.max, c.max - c.min > 1e8 ? c.value + 30000 : c.min + (c.max - c.min) * fraction))),
        ]),
      );
      const target = shapeAdjustmentHandles({ ...s, adjustments: values })[h.index]!;
      const next = adjusted(s, moveShapeAdjustment(s, h.index, target)),
        actual = shapeAdjustmentHandles(next)[h.index]!;
      expect(Math.hypot(actual.x - target.x, actual.y - target.y)).toBeLessThan(300);
      for (const c of actual.controls) {
        expect(Number.isInteger(c.value)).toBe(true);
        expect(c.value).toBeGreaterThanOrEqual(Math.ceil(c.min));
        expect(c.value).toBeLessThanOrEqual(Math.floor(c.max));
      }
    }
});
