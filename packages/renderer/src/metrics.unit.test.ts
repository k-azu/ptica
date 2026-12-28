import { describe, expect, it } from "vitest";
import { type BaselineInput, type FontMetrics, lineBaseline } from "./metrics.ts";

// usWinAscent and usWinDescent of the fonts, in em.
const MEIRYO = { ascent: 1.0601, descent: 0.4399 };
const YU_GOTHIC = { ascent: 0.9902, descent: 0.2969 };
const BIZ_UDPGOTHIC = { ascent: 0.8799, descent: 0.1201 };

/** The baseline from the top of the first line, in em, for a line spacing in percent or, for "30pt" and "12pt" on 14 pt text, fixed. */
function baseline(metrics: FontMetrics, fontAlign: BaselineInput["fontAlign"], spacing: number | string): number {
  const fixed = typeof spacing === "string";
  const height = fixed ? Number.parseFloat(spacing) / 14 : (spacing / 100) * 1.2;
  return lineBaseline(
    { size: 1, height, lineHeight: fixed ? `${height}px` : String(height), ...(fontAlign ? { fontAlign } : {}) },
    metrics,
  );
}

describe("the baseline of a line, measured in the PDF of PowerPoint 16", () => {
  it.each([
    ["Meiryo", undefined, MEIRYO, { 100: 0.849, 150: 1.294, "30pt": 1.551, "12pt": 0.591 }],
    ["Meiryo", "baseline", MEIRYO, { 100: 0.849, 150: 1.294, "30pt": 1.551, "12pt": 0.591 }],
    ["Meiryo", "middle", MEIRYO, { 80: 0.729, 90: 0.823, 100: 0.909, 115: 1.089, 125: 1.209, 200: 2.109, "30pt": 1.851, "12pt": 0.651 }],
    ["Meiryo", "top", MEIRYO, { 80: 0.883, 90: 0.969, 100: 1.063, 115: 1.243, 125: 1.363, 200: 2.264, "30pt": 2.006, "12pt": 0.806 }],
    ["Meiryo", "bottom", MEIRYO, { 80: 0.566, 90: 0.686, 100: 0.806, 115: 0.823, 125: 0.909, 200: 1.586, "30pt": 1.397, "12pt": 0.463 }],
    ["Yu Gothic", "middle", YU_GOTHIC, { 80: 0.766, 90: 0.861, 110: 1.066, 125: 1.246, 200: 2.146 }],
    ["Yu Gothic", "top", YU_GOTHIC, { 80: 0.809, 90: 0.895, 110: 1.109, 125: 1.289, 200: 2.189 }],
    ["Yu Gothic", "bottom", YU_GOTHIC, { 80: 0.672, 90: 0.792, 110: 0.852, 125: 0.981, 200: 1.658 }],
    ["BIZ UDPGothic", "middle", BIZ_UDPGOTHIC, { 80: 0.802, 90: 0.896, 110: 1.102, 125: 1.282, 200: 2.184 }],
    ["BIZ UDPGothic", "top", BIZ_UDPGOTHIC, { 80: 0.708, 90: 0.794, 110: 1.008, 125: 1.188, 200: 2.09 }],
    ["BIZ UDPGothic", "bottom", BIZ_UDPGOTHIC, { 80: 0.836, 90: 0.956, 110: 0.939, 125: 1.068, 200: 1.747 }],
  ] as const)("%s with fontAlign %s", (_font, fontAlign, metrics, measured) => {
    for (const [spacing, expected] of Object.entries(measured)) {
      const value = baseline(metrics, fontAlign, spacing.endsWith("pt") ? spacing : Number(spacing));
      // 0.02 em is 0.4 px for 14 pt text.
      expect(Math.abs(value - expected), `${spacing}: ${value.toFixed(3)} instead of ${expected}`).toBeLessThan(0.02);
    }
  });
});
