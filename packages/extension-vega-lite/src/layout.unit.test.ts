import { describe, expect, it } from "vitest";
import { fitPlacement, mayBeComposite, svgSize, usedFonts } from "./layout.ts";

describe("fitPlacement", () => {
  it("横長の枠では高さを合わせ、左右の余白を均等にする", () => {
    const p = fitPlacement(1165, 400, 834, 328);
    expect(p.scale).toBeCloseTo(400 / 328);
    expect(p.y).toBeCloseTo(0);
    expect(p.x).toBeCloseTo(1165 - 834 * p.scale - p.x);
    expect(834 * p.scale).toBeLessThanOrEqual(1165);
  });
  it("縦長の枠では幅を合わせ、上下の余白を均等にする", () => {
    const p = fitPlacement(300, 900, 864, 400);
    expect(p.scale).toBeCloseTo(300 / 864);
    expect(p.x).toBeCloseTo(0);
    expect(p.y).toBeCloseTo(900 - 400 * p.scale - p.y);
  });
  it("枠より大きい図は縮小し、寸法の不正は拒否する", () => {
    expect(fitPlacement(100, 100, 400, 200)).toEqual({ scale: 0.25, x: 0, y: 25 });
    expect(() => fitPlacement(100, 100, 0, 10)).toThrow("dimensions");
  });
});

it("Vegaが出力したSVGの開始タグから図全体の寸法を読む", () => {
  expect(
    svgSize(
      '<svg xmlns="http://www.w3.org/2000/svg" class="marks" width="834" height="328.5" viewBox="0 0 834 328.5"><rect width="1"/></svg>',
    ),
  ).toEqual({ width: 834, height: 328.5 });
  expect(() => svgSize("<svg></svg>")).toThrow("dimensions");
});

describe("mayBeComposite", () => {
  it("concat・facet・repeatと、encodingのrow・column・facetを複合図の候補にする", () => {
    for (const key of ["hconcat", "vconcat", "concat", "facet", "repeat"]) expect(mayBeComposite({ [key]: [] })).toBe(true);
    for (const channel of ["row", "column", "facet"])
      expect(mayBeComposite({ mark: "bar", encoding: { [channel]: { field: "a" } } })).toBe(true);
  });
  it("単一ビューとlayerは候補にせず、試しのコンパイルを省く", () => {
    expect(mayBeComposite({ mark: "bar", encoding: { x: { field: "a" } } })).toBe(false);
    expect(mayBeComposite({ layer: [{ mark: "bar" }, { mark: "rule" }] })).toBe(false);
  });
});

it("テーマと仕様の各所に書かれたフォント名を、重複なく集める", () => {
  const theme = { fonts: { minor: { latin: "Aptos" }, major: { latin: "Aptos Display" } } } as Parameters<typeof usedFonts>[1];
  const spec = {
    config: { font: "Meiryo", axis: { labelFont: "Yu Gothic" } },
    hconcat: [{ mark: { type: "text", font: "Meiryo" }, title: { text: "題", subtitleFont: "Arial" } }],
  };
  expect(usedFonts(spec, theme).sort()).toEqual(["Aptos", "Aptos Display", "Arial", "Meiryo", "Yu Gothic"]);
  expect(usedFonts({ mark: "bar" }, undefined)).toEqual([]);
});
