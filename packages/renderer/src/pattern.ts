// 柄の塗りと、焦点から広がるグラデーションの描画。
import type { Fill, PatternPreset } from "@ptica/core/engine";

/** The 8 x 8 pixels of each pattern, one byte for a row from the top, with the left pixel in the high bit. Read from a PNG of PowerPoint. */
const BITMAPS: Record<PatternPreset, string> = {
  pct5: "80 00 00 00 08 00 00 00",
  pct10: "80 00 08 00 80 00 08 00",
  pct20: "88 00 22 00 88 00 22 00",
  pct25: "88 22 88 22 88 22 88 22",
  pct30: "AA 44 AA 11 AA 44 AA 11",
  pct40: "AA 55 AA 51 AA 55 AA 15",
  pct50: "AA 55 AA 55 AA 55 AA 55",
  pct60: "EE 55 BB 55 EE 55 BB 55",
  pct70: "77 DD 77 DD 77 DD 77 DD",
  pct75: "77 FF DD FF 77 FF DD FF",
  pct80: "EF FF FE FF EF FF FE FF",
  pct90: "FF FF FF F7 FF FF FF 7F",
  horz: "FF 00 00 00 00 00 00 00",
  vert: "80 80 80 80 80 80 80 80",
  ltHorz: "FF 00 00 00 FF 00 00 00",
  ltVert: "88 88 88 88 88 88 88 88",
  dkHorz: "FF FF 00 00 FF FF 00 00",
  dkVert: "CC CC CC CC CC CC CC CC",
  narHorz: "FF 00 FF 00 FF 00 FF 00",
  narVert: "55 55 55 55 55 55 55 55",
  dashHorz: "F0 00 00 00 0F 00 00 00",
  dashVert: "80 80 80 80 08 08 08 08",
  cross: "FF 80 80 80 80 80 80 80",
  dnDiag: "80 40 20 10 08 04 02 01",
  upDiag: "01 02 04 08 10 20 40 80",
  ltDnDiag: "88 44 22 11 88 44 22 11",
  ltUpDiag: "11 22 44 88 11 22 44 88",
  dkDnDiag: "CC 66 33 99 CC 66 33 99",
  dkUpDiag: "33 66 CC 99 33 66 CC 99",
  wdDnDiag: "C1 E0 70 38 1C 0E 07 83",
  wdUpDiag: "83 07 0E 1C 38 70 E0 C1",
  dashDnDiag: "00 00 88 44 22 11 00 00",
  dashUpDiag: "00 00 11 22 44 88 00 00",
  diagCross: "81 42 24 18 18 24 42 81",
  smCheck: "99 66 66 99 99 66 66 99",
  lgCheck: "F0 F0 F0 F0 0F 0F 0F 0F",
  smGrid: "FF 88 88 88 FF 88 88 88",
  lgGrid: "FF 80 80 80 80 80 80 80",
  dotGrid: "AA 00 80 00 80 00 80 00",
  smConfetti: "80 08 40 02 10 01 20 04",
  lgConfetti: "B1 30 03 1B D8 C0 0C 8D",
  horzBrick: "FF 80 80 80 FF 08 08 08",
  diagBrick: "01 02 04 08 18 24 42 81",
  solidDmnd: "10 38 7C FE 7C 38 10 00",
  openDmnd: "82 44 28 10 28 44 82 01",
  dotDmnd: "80 00 22 00 08 00 22 00",
  plaid: "AA 55 AA 55 F0 F0 F0 F0",
  sphere: "77 89 8F 8F 77 98 F8 F8",
  weave: "88 54 22 45 88 14 22 51",
  divot: "00 10 08 10 00 80 01 80",
  shingle: "03 84 48 30 0C 02 01 01",
  wave: "00 18 25 C0 00 18 25 C0",
  trellis: "FF 66 FF 99 FF 66 FF 99",
  zigZag: "81 42 24 18 81 42 24 18",
};
/** PowerPoint smooths the lines of these patterns. The pixels beside a line hold a quarter of the foreground. */
const SMOOTHED: ReadonlySet<PatternPreset> = new Set(["dnDiag", "upDiag", "diagCross"]);

/** The pixels of an 8 x 8 pattern that hold the foreground, and how much of it. */
export function patternCells(preset: PatternPreset): { x: number; y: number; opacity: number }[] {
  const rows = BITMAPS[preset].split(" ").map((row) => parseInt(row, 16));
  const filled = (x: number, y: number) => ((rows[(y + 8) % 8]! >> (7 - ((x + 8) % 8))) & 1) === 1;
  const cells: { x: number; y: number; opacity: number }[] = [];
  for (let y = 0; y < 8; y++)
    for (let x = 0; x < 8; x++) {
      if (filled(x, y)) cells.push({ x, y, opacity: 1 });
      else if (SMOOTHED.has(preset) && (filled(x - 1, y) || filled(x + 1, y))) cells.push({ x, y, opacity: 0.25 });
    }
  return cells;
}

/** 柄の1枚分のSVG（前景・背景はCSSの色）。size は1枚の一辺。 */
export function patternTileSvg(preset: PatternPreset, foreground: string, background: string, size: number): string {
  const pixel = size / 8;
  const rects = patternCells(preset)
    .map(({ x, y, opacity }) => `<rect x="${x * pixel}" y="${y * pixel}" width="${pixel}" height="${pixel}" fill-opacity="${opacity}"/>`)
    .join("");
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" shape-rendering="crispEdges"><rect width="${size}" height="${size}" fill="${background}"/><g fill="${foreground}">${rects}</g></svg>`;
}

/** 外側の円は基準矩形の外接円。fillToRectは円の中心ではなく内側の焦点を動かす。 */
export function pathGradientGeometry(
  path: NonNullable<Extract<Fill, { kind: "gradient" }>["path"]>,
  width: number,
  height: number,
): { cx: number; cy: number; fx: number; fy: number; radius: number } {
  const f = path.focus;
  const fx = (width * (f.left + 100000 - f.right)) / 200000;
  const fy = (height * (f.top + 100000 - f.bottom)) / 200000;
  return { cx: width / 2, cy: height / 2, fx, fy, radius: Math.hypot(width, height) / 2 };
}
