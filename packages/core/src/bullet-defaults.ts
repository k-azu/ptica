import { points } from "./factory.ts";

// 標準ボタンを押したときの最小のぶら下げ幅。文字サイズの境界と記号・番号の差は
// PowerPointの標準UIで確認し、期待値をtools/visual/fixtures/bullet-defaults.jsonに保持する。
const defaults = [
  [1200, 13.5, 18],
  [1800, 22.5, 27],
  [2500, 27, 36],
  [3500, 36, 40.5],
  [4400, 45, 58.5],
  [5600, 54, 72],
  [7200, 67.5, 90],
  [400000, 90, 108],
] as const;

export function defaultBulletIndent(size: number, numbered: boolean): number {
  const row = defaults.find(([limit]) => size <= limit) ?? defaults[defaults.length - 1]!;
  return points(row[numbered ? 2 : 1]);
}
