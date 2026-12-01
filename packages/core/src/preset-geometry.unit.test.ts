import { expect, it } from "vitest";
import { createFrame, createShape } from "./factory.ts";
import { isPresetGeometry, PRESET_NAMES, presetConnection, presetOutline, shapeTextRect } from "./preset-geometry.ts";

it("187種類の標準図形だけを受け付ける", () => {
  expect(PRESET_NAMES).toHaveLength(187);
  expect(new Set(PRESET_NAMES).size).toBe(187);
  expect(isPresetGeometry("triangle")).toBe(true);
  expect(isPresetGeometry("toString")).toBe(false);
  expect(isPresetGeometry("custom")).toBe(false);
});
it.each(PRESET_NAMES)("%sを縦長・横長・寸法0でも有限のパスとして評価する", (name) => {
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
it("矩形・三角形・楕円の輪郭を標準座標から求める", () => {
  expect(presetOutline("rect", 200, 100).paths[0]!.d).toBe("M 0 0 L 200 0 L 200 100 L 0 100 Z");
  expect(presetOutline("triangle", 200, 100).paths[0]!.d).toBe("M 0 100 L 100 0 L 200 100 Z");
  expect(presetOutline("ellipse", 200, 100).paths[0]!.d).toBe(
    "M 0 50 A 100 50 0 0 1 100 0 A 100 50 0 0 1 200 50 A 100 50 0 0 1 100 100 A 100 50 0 0 1 0 50 Z",
  );
});
it("調整値・複数パスの塗り・曲線を保持する", () => {
  const normal = presetOutline("rightArrow", 200, 100),
    adjusted = presetOutline("rightArrow", 200, 100, { adj1: 25000, adj2: 25000 });
  expect(adjusted.paths).not.toEqual(normal.paths);
  expect(presetOutline("cube", 200, 100).paths.map((p) => p.fill)).toContain("darkenLess");
  expect(presetOutline("curvedConnector3", 200, 100).paths[0]!.d).toContain("C ");
  expect(presetOutline("donut", 200, 100).paths[0]!.d.match(/M /gu)).toHaveLength(2);
});
it("文字領域と接続点を標準定義から求める", () => {
  const diamond = createShape("d", "diamond", createFrame(0, 0, 200, 100));
  expect(shapeTextRect(diamond)).toEqual({ x: 50, y: 25, cx: 100, cy: 50 });
  expect(presetConnection(diamond, "top")).toMatchObject({ x: 100, y: 0 });
  const ellipse = createShape("e", "ellipse", createFrame(0, 0, 200, 100));
  expect(presetConnection(ellipse, "left")).toMatchObject({ x: 0, y: 50 });
});

it("図表の背景の塗りが内部の線を隠さないよう、塗りの後に線を描く", () => {
  const paths = presetOutline("chartPlus", 200, 100).paths;
  expect(paths).toHaveLength(2);
  expect(paths[0]).toMatchObject({ fill: "norm", stroke: false });
  expect(paths[1]).toMatchObject({ fill: "none", stroke: true });
  expect(paths[1]!.d).toBe("M 100 0 L 100 100 M 0 50 L 200 50");
});
