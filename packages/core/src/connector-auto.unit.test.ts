import { expect, it } from "vitest";
import { autoConnectorRoute } from "./connector-auto.ts";
import { connectionPoint, type LinePoint } from "./connectors.ts";
import { createFrame, createShape } from "./factory.ts";

const sides = ["right", "bottom", "left", "top"] as const;
const direction = (a: LinePoint, b: LinePoint) => (a.x === b.x ? (a.y < b.y ? "bottom" : "top") : a.x < b.x ? "right" : "left");

it.each([
  [3000000, 0],
  [0, 3000000],
  [-3000000, 400000],
  [300000, -3000000],
  [3000000, 3000000],
  [1000001, 0],
])("配置（%i, %i）で、接続する辺の全16通りを外向きに直交させる", (x, y) => {
  const a = createShape("a", "rect", createFrame(0, 0, 1000000, 1000000)),
    b = createShape("b", "rect", createFrame(x, y, 1000000, 1000000));
  for (const from of sides)
    for (const to of sides) {
      const start = connectionPoint(a, from),
        end = connectionPoint(b, to);
      const { frame, connectorPath } = autoConnectorRoute(start, end, { element: a, side: from }, { element: b, side: to });
      const points = connectorPath.points.map((p) => ({ x: p.x + frame.x, y: p.y + frame.y }));
      expect(points[0]).toEqual(start);
      expect(points.at(-1)).toEqual(end);
      expect(direction(points[0]!, points[1]!)).toBe(from);
      expect(direction(points.at(-1)!, points.at(-2)!)).toBe(to);
      for (let i = 1; i < points.length; i++) {
        const p = points[i - 1]!,
          q = points[i]!;
        expect(Number(p.x === q.x) + Number(p.y === q.y)).toBe(1);
        if (i > 1) expect(p.x === q.x).not.toBe(points[i - 2]!.x === p.x);
        for (const { frame: r } of [a, b]) {
          const crosses =
            p.y === q.y
              ? p.y > r.y && p.y < r.y + r.cy && Math.min(p.x, q.x) < r.x + r.cx && Math.max(p.x, q.x) > r.x
              : p.x > r.x && p.x < r.x + r.cx && Math.min(p.y, q.y) < r.y + r.cy && Math.max(p.y, q.y) > r.y;
          expect(crosses, JSON.stringify({ from, to, points })).toBe(false);
        }
      }
    }
});
