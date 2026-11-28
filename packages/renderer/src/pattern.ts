// 柄の塗りと、焦点から広がるグラデーションの描画。
import type { Fill, PatternPreset } from "@ptica/core/engine";

/**
 * 柄の8×8の点の並び（各行の上位ビットが左端、1が前景）。柄の名前から組んだ近似で、PowerPointの画素とは一致しない。
 * 濃度の柄（pct）は8×8の組織的ディザの閾値で作る。
 */
const BAYER = [
  [0, 32, 8, 40, 2, 34, 10, 42],
  [48, 16, 56, 24, 50, 18, 58, 26],
  [12, 44, 4, 36, 14, 46, 6, 38],
  [60, 28, 52, 20, 62, 30, 54, 22],
  [3, 35, 11, 43, 1, 33, 9, 41],
  [51, 19, 59, 27, 49, 17, 57, 25],
  [15, 47, 7, 39, 13, 45, 5, 37],
  [63, 31, 55, 23, 61, 29, 53, 21],
];
type Cell = (x: number, y: number) => boolean;
const mod = (n: number, m: number) => ((n % m) + m) % m;
const diagonal =
  (width: number, up: boolean): Cell =>
  (x, y) =>
    mod(up ? x + y - 7 : x - y, 8) < width;
const CELLS: Record<PatternPreset, Cell> = {
  pct5: (x, y) => BAYER[y]![x]! < 3,
  pct10: (x, y) => BAYER[y]![x]! < 6,
  pct20: (x, y) => BAYER[y]![x]! < 13,
  pct25: (x, y) => BAYER[y]![x]! < 16,
  pct30: (x, y) => BAYER[y]![x]! < 19,
  pct40: (x, y) => BAYER[y]![x]! < 26,
  pct50: (x, y) => BAYER[y]![x]! < 32,
  pct60: (x, y) => BAYER[y]![x]! < 38,
  pct70: (x, y) => BAYER[y]![x]! < 45,
  pct75: (x, y) => BAYER[y]![x]! < 48,
  pct80: (x, y) => BAYER[y]![x]! < 51,
  pct90: (x, y) => BAYER[y]![x]! < 58,
  horz: (_, y) => y % 4 === 0,
  vert: (x) => x % 4 === 0,
  ltHorz: (_, y) => y % 4 === 0,
  ltVert: (x) => x % 4 === 0,
  dkHorz: (_, y) => y % 4 < 2,
  dkVert: (x) => x % 4 < 2,
  narHorz: (_, y) => y % 2 === 0,
  narVert: (x) => x % 2 === 0,
  dashHorz: (x, y) => (y === 0 && x < 4) || (y === 4 && x >= 4),
  dashVert: (x, y) => (x === 0 && y < 4) || (x === 4 && y >= 4),
  cross: (x, y) => x % 4 === 0 || y % 4 === 0,
  dnDiag: diagonal(2, false),
  upDiag: diagonal(2, true),
  ltDnDiag: diagonal(1, false),
  ltUpDiag: diagonal(1, true),
  dkDnDiag: diagonal(3, false),
  dkUpDiag: diagonal(3, true),
  wdDnDiag: diagonal(4, false),
  wdUpDiag: diagonal(4, true),
  dashDnDiag: (x, y) => mod(x - y, 4) === 0 && y % 4 < 2,
  dashUpDiag: (x, y) => mod(x + y - 3, 4) === 0 && y % 4 < 2,
  diagCross: (x, y) => mod(x - y, 4) === 0 || mod(x + y - 3, 4) === 0,
  smCheck: (x, y) => (Math.floor(x / 2) + Math.floor(y / 2)) % 2 === 0,
  lgCheck: (x, y) => (Math.floor(x / 4) + Math.floor(y / 4)) % 2 === 0,
  smGrid: (x, y) => x % 4 === 0 || y % 4 === 0,
  lgGrid: (x, y) => x === 0 || y === 0,
  dotGrid: (x, y) => (x === 0 && y % 2 === 0) || (y === 0 && x % 2 === 0),
  smConfetti: (x, y) => mod(x * 3 + y * 5, 8) === 0,
  lgConfetti: (x, y) => mod(Math.floor(x / 2) * 3 + Math.floor(y / 2) * 5, 4) === 0 && (x + y) % 2 === 0,
  horzBrick: (x, y) => y % 4 === 0 || (y < 4 ? x === 0 : x === 4),
  diagBrick: (x, y) => mod(x + y - 7, 8) === 0 || (y >= 4 && mod(x - y, 8) === 0),
  solidDmnd: (x, y) => Math.abs(x - 3.5) + Math.abs(y - 3.5) <= 3.5,
  openDmnd: (x, y) => mod(x - y, 8) === 0 || mod(x + y - 7, 8) === 0,
  dotDmnd: (x, y) => mod(x + y, 4) === 0 && mod(x - y, 4) === 0 && (x + y) % 8 === 0,
  plaid: (x, y) => (y < 2 && x % 2 === 0) || (x < 2 && y % 2 === 0) || (x < 2 && y < 2),
  sphere: (x, y) => (x - 3.5) ** 2 + (y - 3.5) ** 2 <= 12 && !(x <= 2 && y <= 2 && (x - 2) ** 2 + (y - 2) ** 2 <= 1),
  weave: (x, y) => (y < 4 ? mod(x - y, 8) < 2 : mod(x + y - 7, 8) < 2),
  divot: (x, y) => (x === 2 && (y === 1 || y === 3)) || (x === 3 && y === 2) || (x === 6 && (y === 5 || y === 7)) || (x === 5 && y === 6),
  shingle: (x, y) => y === 0 || mod(x - y, 8) === 0,
  wave: (x, y) => y === Math.round(2 + 1.5 * Math.sin((x * Math.PI) / 4)),
  trellis: (x, y) => y % 2 === 0 || mod(x + (y % 4 === 1 ? 0 : 2), 4) < 2,
  zigZag: (x, y) => y % 4 === (x % 8 < 4 ? x % 4 : 3 - (x % 4)),
};

/** 8×8の前景の位置。 */
export function patternCells(preset: PatternPreset): [number, number][] {
  const cell = CELLS[preset];
  const result: [number, number][] = [];
  for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) if (cell(x, y)) result.push([x, y]);
  return result;
}

/** 柄の1画素の大きさ（EMU）。PowerPointは画面の1画素（96dpiで0.75pt）で柄を描く。 */
export const PATTERN_PIXEL_EMU = 9525;

/** 柄の1枚分のSVG（前景・背景はCSSの色）。size は1枚の一辺。 */
export function patternTileSvg(preset: PatternPreset, foreground: string, background: string, size: number): string {
  const pixel = size / 8;
  const rects = patternCells(preset)
    .map(([x, y]) => `<rect x="${x * pixel}" y="${y * pixel}" width="${pixel}" height="${pixel}"/>`)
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
