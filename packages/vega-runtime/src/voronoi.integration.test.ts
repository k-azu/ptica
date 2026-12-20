import { OperationError } from "@ptica/core";
import { expect, it } from "vitest";
import { logger, parse, View } from "./index.js";

async function render(values: object[], extra = {}) {
  return new View(
    parse({
      signals: [{ name: "w", value: 100 }],
      data: [{ name: "points", values, transform: [{ type: "voronoi", x: "x", y: "y", size: [{ signal: "w" }, 100], ...extra }] }],
    }),
    { renderer: "none" },
  ).runAsync();
}
function coordinates(path: string): number[] {
  return path.match(/-?\d+(?:\.\d+)?(?:e[+-]?\d+)?/g)!.map(Number);
}
it("隣接する点の中間に境界を作り、全セルを指定寸法へ切り取る", async () => {
  const view = await render([
    { x: 25, y: 50 },
    { x: 75, y: 50 },
  ]);
  try {
    const [left, right] = view.data("points");
    expect(Math.max(...coordinates(left.path).filter((_, i) => i % 2 === 0))).toBe(50);
    expect(Math.min(...coordinates(right.path).filter((_, i) => i % 2 === 0))).toBe(50);
    expect(coordinates(left.path).every((n) => n >= 0 && n <= 100)).toBe(true);
    await view.signal("w", 200).runAsync();
    expect(Math.max(...coordinates(view.data("points")[1].path).filter((_, i) => i % 2 === 0))).toBe(200);
  } finally {
    view.finalize();
  }
});
it("追加・移動・削除で既存の選択領域を再計算する", async () => {
  const view = await render([{ x: 25, y: 50 }]);
  try {
    const first = view.data("points")[0];
    const original = first.path;
    await view.change("points", view.changeset().insert({ x: 75, y: 50 })).runAsync();
    const divided = first.path;
    expect(divided).not.toBe(original);
    await view.change("points", view.changeset().modify(first, "x", 5)).runAsync();
    expect(first.path).not.toBe(divided);
    await view
      .change(
        "points",
        view.changeset().remove((t: { x: number }) => t.x === 75),
      )
      .runAsync();
    expect(first.path).toBe(original);
  } finally {
    view.finalize();
  }
});
it("空・重複・欠損・一直線の点でも不正なパスを作らない", async () => {
  for (const values of [
    [],
    [{ x: 50, y: 50 }],
    [
      { x: 50, y: 50 },
      { x: 50, y: 50 },
    ],
    [
      { x: NaN, y: 50 },
      { x: Infinity, y: 50 },
      { x: 50, y: 50 },
    ],
    [
      { x: 10, y: 0 },
      { x: 50, y: 0 },
      { x: 90, y: 0 },
    ],
  ]) {
    const view = await render(values);
    try {
      const paths = view
        .data("points")
        .map((t) => t.path)
        .filter(Boolean);
      expect(paths.length).toBe(values.length === 0 ? 0 : values.length === 3 && values[0]!.y === 0 ? 3 : 1);
      for (const path of paths) {
        expect(path).toMatch(/^M.+Z$/);
        expect(path).not.toMatch(/NaN|Infinity/);
      }
    } finally {
      view.finalize();
    }
  }
});
it("extentと出力フィールド名を尊重する", async () => {
  const view = await render([{ x: 0, y: 0 }], {
    extent: [
      [-20, -30],
      [40, 60],
    ],
    as: "cell",
  });
  try {
    const [point] = view.data("points");
    expect(point.path).toBeUndefined();
    expect(new Set(coordinates(point.cell))).toEqual(new Set([-20, -30, 40, 60]));
  } finally {
    view.finalize();
  }
});
it("reports an extent that is not a finite range as an OperationError, in English", async () => {
  const log = logger();
  const errors: unknown[] = [];
  log.error = (...args: unknown[]) => {
    errors.push(...args);
    return log;
  };
  const view = await new View(
    parse({
      data: [
        {
          name: "points",
          values: [{ x: 0, y: 0 }],
          transform: [
            {
              type: "voronoi",
              x: "x",
              y: "y",
              extent: [
                [40, 0],
                [-20, 60],
              ],
            },
          ],
        },
      ],
    }),
    { renderer: "none", logger: log },
  ).runAsync();
  view.finalize();
  expect(errors).toEqual([
    expect.objectContaining({
      message: "The voronoi extent must be a finite range with its minimum before its maximum.",
      code: "render-failed",
    }),
  ]);
  expect(errors[0]).toBeInstanceOf(OperationError);
});
