import { describe, expect, it } from "vitest";
import { bubbleShade } from "./bubble-shading.ts";

describe("立体バブルの照明", () => {
  // 合成したバブルをPowerPointから直接PNGへ出力した内側の画素。
  // 係数の推定には青だけを使い、赤・緑は別の系列色でも同じ照明になることを検証する。
  it.each([
    {
      color: [68, 114, 196],
      pixels: [
        [75, 122, 209],
        [101, 151, 239],
        [44, 70, 116],
        [48, 72, 114],
      ],
    },
    {
      color: [196, 60, 50],
      pixels: [
        [209, 67, 57],
        [239, 91, 81],
        [116, 38, 33],
        [114, 43, 38],
      ],
    },
    {
      color: [58, 156, 82],
      pixels: [
        [65, 166, 89],
        [89, 197, 115],
        [38, 93, 52],
        [43, 94, 55],
      ],
    },
  ])("系列色 $color の明部と暗部を再現する", ({ color, pixels }) => {
    for (const [i, [x, y]] of [
      [0, 0],
      [-0.4, -0.4],
      [0.5, 0.4],
      [0, 0.8],
    ].entries()) {
      const actual = bubbleShade(color, x!, y!);
      for (let channel = 0; channel < 3; channel++) {
        expect(Math.abs(actual[channel]! - pixels[i]![channel]!)).toBeLessThanOrEqual(8);
      }
    }
  });
});
