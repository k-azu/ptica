import { PNG } from "pngjs";
import { describe, expect, it } from "vitest";
import { assessSlide, comparePixels, DEFAULT_LIMITS } from "./compare.ts";
import { findMissingContent } from "./content.ts";
import { compareRegions, type ImageRegion } from "./regions.ts";

type Color = readonly [number, number, number];
type Point = readonly [number, number];
type Draw = (png: PNG) => void;

const BLACK: Color = [0, 0, 0];
const TEXT_GRAY: Color = [89, 89, 89];
const BAR_BLUE: Color = [21, 96, 130];

function picture(...draws: Draw[]): PNG {
  const png = new PNG({ width: 1280, height: 720 });
  png.data.fill(255);
  for (const draw of draws) draw(png);
  return png;
}

function blend(png: PNG, x: number, y: number, color: Color, coverage: number) {
  const at = (y * png.width + x) * 4;
  for (const [c, value] of color.entries()) png.data[at + c] = Math.round(png.data[at + c]! * (1 - coverage) + value * coverage);
}

const rect =
  (x: number, y: number, width: number, height: number, color: Color = BLACK): Draw =>
  (png) => {
    for (let row = y; row < y + height; row++) for (let col = x; col < x + width; col++) blend(png, col, row, color, 1);
  };

const stroke =
  ([x0, y0]: Point, [x1, y1]: Point, thickness: number, color: Color = BLACK): Draw =>
  (png) => {
    const length = Math.hypot(x1 - x0, y1 - y0);
    for (let y = Math.floor(Math.min(y0, y1)) - 2; y <= Math.max(y0, y1) + 2; y++)
      for (let x = Math.floor(Math.min(x0, x1)) - 2; x <= Math.max(x0, x1) + 2; x++) {
        const along = Math.max(0, Math.min(length, ((x - x0) * (x1 - x0) + (y - y0) * (y1 - y0)) / length));
        const distance = Math.hypot(x - x0 - (along * (x1 - x0)) / length, y - y0 - (along * (y1 - y0)) / length);
        blend(png, x, y, color, Math.max(0, Math.min(1, thickness / 2 + 0.5 - distance)));
      }
  };

const polyline = (points: Point[], thickness: number, color: Color): Draw[] =>
  points.slice(1).map((point, i) => stroke(points[i]!, point, thickness, color));

const tickLabel =
  (x: number, y: number): Draw =>
  (png) => {
    for (const side of [rect(x, y, 6, 1, TEXT_GRAY), rect(x, y + 10, 6, 1, TEXT_GRAY), rect(x, y, 1, 11, TEXT_GRAY)]) side(png);
    rect(x + 5, y, 1, 11, TEXT_GRAY)(png);
  };

function judge(ours: PNG, reference: PNG, region: Omit<ImageRegion, "elementId">) {
  return assessSlide(
    {
      boxes: [],
      issues: [],
      diffRatio: comparePixels(ours, reference, 1).ratio,
      regions: compareRegions(ours, reference, [{ elementId: "element", ...region }], DEFAULT_LIMITS.regionPixelRatio, 1),
      missingContent: findMissingContent(ours, reference),
      chartTexts: [],
    },
    DEFAULT_LIMITS,
  );
}

const chartFrame = { x: 58, y: 96, width: 1162, height: 586 };
const bars = [rect(160, 300, 80, 300, BAR_BLUE), rect(520, 200, 80, 400, BAR_BLUE), rect(880, 400, 80, 200, BAR_BLUE)];
const labelRows = [180, 240, 300, 360, 420, 480, 540, 600];

describe("content that the share of differing pixels does not notice", () => {
  it.each<{ name: string; drawn: Draw[]; shared?: Draw[]; region?: Omit<ImageRegion, "elementId"> }>([
    {
      name: "a 1 px diagonal arrow",
      drawn: [stroke([200, 200], [600, 500], 1), stroke([600, 500], [588, 497], 1), stroke([600, 500], [595, 489], 1)],
      region: { x: 198, y: 198, width: 404, height: 304 },
    },
    {
      name: "a thin line of a chart",
      drawn: polyline([[200, 500], [480, 380], [760, 420], [1040, 240]], 2, [233, 113, 50]), // biome-ignore format: one point per vertex
      shared: polyline([[200, 560], [480, 520], [760, 440], [1040, 460]], 2, BAR_BLUE), // biome-ignore format: one point per vertex
    },
    { name: "every tick label of an axis", drawn: labelRows.map((y) => tickLabel(70, y)), shared: bars },
    {
      name: "a character of low contrast hidden behind a bar",
      drawn: [rect(538, 416, 10, 1, TEXT_GRAY), rect(537, 425, 12, 1, TEXT_GRAY)],
      shared: bars,
    },
  ])("fails when $name is lost, although the pixel ratios pass", ({ drawn, shared = [], region = chartFrame }) => {
    const complete = picture(...shared, ...drawn);
    const damaged = picture(...shared);
    const lost = { content: false, layout: true, appearance: true, passed: false };
    expect(judge(damaged, complete, region)).toEqual(lost);
    expect(judge(complete, damaged, region)).toEqual(lost);
  });

  it("names the picture that lost each mark and where the mark was", () => {
    const ours = picture(rect(100, 120, 30, 4));
    const reference = picture(rect(700, 500, 4, 25));
    expect(findMissingContent(ours, reference)).toEqual([
      { missingFrom: "reference", x: 100, y: 120, width: 30, height: 4, pixels: 120 },
      { missingFrom: "web", x: 700, y: 500, width: 4, height: 25, pixels: 100 },
    ]);
  });

  it("reports each lost label once, at its own place", () => {
    const found = findMissingContent(picture(...bars), picture(...bars, ...labelRows.map((y) => tickLabel(70, y))));
    expect(found.toSorted((a, b) => a.y - b.y)).toEqual(
      labelRows.map((y) => ({ missingFrom: "web", x: 70, y, width: 6, height: 11, pixels: 30 })),
    );
  });

  it("reports a stroke drawn in another color as lost on both sides", () => {
    const found = findMissingContent(picture(rect(100, 100, 40, 2, [200, 30, 30])), picture(rect(100, 100, 40, 2, [30, 30, 200])));
    expect(found.map((f) => f.missingFrom).sort()).toEqual(["reference", "web"]);
  });
});

describe("differences between renderers that lose nothing", () => {
  const box = { x: 298, y: 198, width: 204, height: 104 };
  const dither: Draw = (png) => {
    for (let y = 210; y < 290; y += 3) for (let x = 310; x < 490; x += 3) blend(png, x, y, [70, 130, 160], 1);
  };
  const fill = rect(300, 200, 200, 100, BAR_BLUE);
  it.each<{ name: string; ours: Draw[]; reference: Draw[] }>([
    { name: "identical pictures", ours: [...bars, tickLabel(70, 180)], reference: [...bars, tickLabel(70, 180)] },
    { name: "a shape shifted by 1 px", ours: [rect(301, 201, 200, 100, BAR_BLUE)], reference: [fill] },
    {
      name: "a thin line on another subpixel position",
      ours: [stroke([310, 210], [490, 290], 1)],
      reference: [stroke([310, 210.5], [490, 290.5], 1)],
    },
    {
      name: "a sharp line that the other renderer spreads over two rows",
      ours: [rect(310, 250, 180, 1, [113, 113, 113])],
      reference: [rect(310, 249, 180, 2, [191, 191, 191])],
    },
    { name: "isolated dither pixels in a large fill", ours: [fill], reference: [fill, dither] },
  ])("accepts $name", ({ ours, reference }) => {
    expect(findMissingContent(picture(...ours), picture(...reference))).toEqual([]);
    expect(findMissingContent(picture(...reference), picture(...ours))).toEqual([]);
    expect(judge(picture(...ours), picture(...reference), box).content).toBe(true);
  });
});
