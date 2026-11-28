import type { PresetDefinition } from "./geometry.ts";
import { PRESET_DEFINITIONS } from "./preset-data.ts";
import type { PresetGeometry } from "./preset-names.ts";

const RAD = Math.PI / 10800000;
const FULL = 21600000;
const FORMULA_ARGS: Record<string, number> = {
  val: 1,
  "+-": 3,
  "*/": 3,
  "+/": 3,
  "?:": 3,
  abs: 1,
  at2: 2,
  cat2: 3,
  sat2: 3,
  cos: 2,
  sin: 2,
  tan: 2,
  min: 2,
  max: 2,
  mod: 3,
  pin: 3,
  sqrt: 1,
};
/** 輪郭と調整ハンドルで共通のガイド式を評価する。 */
export function presetGuideValues(
  name: PresetGeometry,
  width: number,
  height: number,
  adjustments: Readonly<Record<string, number>> = {},
): (token: string | undefined) => number {
  const def = PRESET_DEFINITIONS[name];
  return geometryGuideValues(def, width, height, adjustments, name);
}

export function geometryGuideValues(
  def: Pick<PresetDefinition, "guides" | "adjustments">,
  width: number,
  height: number,
  adjustments: Readonly<Record<string, number>> = {},
  name = "custom",
): (token: string | undefined) => number {
  const w = Math.max(0, width),
    h = Math.max(0, height),
    ss = Math.min(w, h);
  const vars: Record<string, number> = { w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls: Math.max(w, h) };
  for (const d of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
    vars[`wd${d}`] = w / d;
    vars[`hd${d}`] = h / d;
    vars[`ssd${d}`] = ss / d;
  }
  for (const d of [2, 4, 8]) for (let n = 1; n < d; n++) vars[`${n === 1 ? "" : n}cd${d}`] = (FULL * n) / d;
  const value = (s: string | undefined): number => {
    if (s === undefined) return 0;
    if (Object.hasOwn(vars, s)) return vars[s]!;
    const n = Number(s);
    if (!/^[+-]?\d+$/u.test(s) || !Number.isSafeInteger(n)) throw new Error(`Undefined shape guide: ${name}.${s}`);
    return n;
  };
  const formula = (s: string): number => {
    const [op, ...args] = s.trim().split(/\s+/u),
      [x = 0, y = 0, z = 0] = args.map(value);
    // 標準プリセットにも末尾に余分な0を含む定義がある。既存と同じく必要な引数だけ使う。
    if (!op || args.length < (FORMULA_ARGS[op] ?? Infinity)) throw new Error(`Invalid shape guide formula argument: ${name}.${s}`);
    switch (op) {
      case "val":
        return x;
      case "+-":
        return x + y - z;
      case "*/":
        return y === 0 || z === 0 ? 0 : (x * y) / z;
      case "+/":
        return z === 0 ? 0 : (x + y) / z;
      case "?:":
        return x > 0 ? y : z;
      case "abs":
        return Math.abs(x);
      case "at2":
        return Math.atan2(y, x) / RAD;
      case "cat2":
        return x * Math.cos(Math.atan2(z, y));
      case "sat2":
        return x * Math.sin(Math.atan2(z, y));
      case "cos":
        return x * Math.cos(y * RAD);
      case "sin":
        return x * Math.sin(y * RAD);
      case "tan":
        return x * Math.tan(y * RAD);
      case "min":
        return Math.min(x, y);
      case "max":
        return Math.max(x, y);
      case "mod":
        return Math.hypot(x, y, z);
      case "pin":
        return Math.max(x, Math.min(y, z));
      case "sqrt":
        return Math.sqrt(Math.max(0, x));
      default:
        throw new Error(`Unsupported shape guide formula: ${op}`);
    }
  };
  const set = (key: string, result: number) => {
    if (!Number.isFinite(result)) throw new Error(`Nonfinite shape guide: ${name}.${key}`);
    vars[key] = result;
  };
  for (const [key, fmla] of def.adjustments) set(key!, Object.hasOwn(adjustments, key!) ? adjustments[key!]! : formula(fmla!));
  for (const [key, fmla] of def.guides) set(key!, formula(fmla!));
  return value;
}
