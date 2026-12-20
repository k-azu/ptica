import { OperationError } from "./errors.ts";
import type { PresetDefinition } from "./geometry.ts";
import { PRESET_DEFINITIONS } from "./preset-data.ts";
import type { PresetGeometry } from "./preset-names.ts";

/** Radians per unit of a DrawingML angle, which is 1/60000 degree. */
export const RAD = Math.PI / 10800000;
/** A full turn as a DrawingML angle. */
export const FULL = 21600000;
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

type GuideSource = Pick<PresetDefinition, "guides" | "adjustments">;
/** Every compiled formula has the same shape: three resolved arguments, each a slot (>= 0) or a constant (slot -1). */
interface CompiledFormula {
  source: string;
  op: string;
  code: number;
  /** The first argument that names no guide or integer. Reported before argument count errors, as during parsing. */
  undefinedToken: string | undefined;
  invalid: boolean;
  slot0: number;
  slot1: number;
  slot2: number;
  const0: number;
  const1: number;
  const2: number;
}
interface CompiledGuides {
  adjustments: readonly (readonly string[])[];
  guides: readonly (readonly string[])[];
  slots: Map<string, number>;
  adjustmentFormulas: { key: string; slot: number; formula: CompiledFormula }[];
  guideFormulas: { key: string; slot: number; formula: CompiledFormula }[];
}

const DIVISORS = [2, 3, 4, 5, 6, 8, 10, 12, 16, 32];
// The values are filled by position in geometryGuideValues, in this order. A unit test checks every name against its value.
const BUILTINS = ["w", "h", "l", "t", "r", "b", "hc", "vc", "ss", "ls"];
for (const d of DIVISORS) BUILTINS.push(`wd${d}`, `hd${d}`, `ssd${d}`);
for (const d of [2, 4, 8]) for (let n = 1; n < d; n++) BUILTINS.push(`${n === 1 ? "" : n}cd${d}`);
const compiledGuides = new WeakMap<GuideSource, CompiledGuides>();
const OP_CODES = new Map(
  ["val", "+-", "*/", "+/", "?:", "abs", "at2", "cat2", "sat2", "cos", "sin", "tan", "min", "max", "mod", "pin", "sqrt"].map((op, i) => [
    op,
    i,
  ]),
);

/**
 * Parse each formula once and resolve its arguments to the guide defined at that point. Evaluation then follows the
 * same order, values and errors as interpreting the formulas, without splitting strings for every evaluation.
 */
function compileGuides(def: GuideSource): CompiledGuides {
  const cached = compiledGuides.get(def);
  // Definitions are treated as immutable, but recompile if a caller replaced or edited them in place.
  if (cached && sameEntries(cached.adjustments, def.adjustments) && sameEntries(cached.guides, def.guides)) return cached;
  const slots = new Map<string, number>(BUILTINS.map((name, i) => [name, i]));
  const slot = (key: string) => {
    if (!slots.has(key)) slots.set(key, slots.size);
    return slots.get(key)!;
  };
  const compile = (source: string): CompiledFormula => {
    const [op = "", ...tokens] = source.trim().split(/\s+/u);
    let undefinedToken: string | undefined;
    const resolved = tokens.map((token) => {
      if (slots.has(token)) return { slot: slots.get(token)!, constant: 0 };
      const n = Number(token);
      if (!/^[+-]?\d+$/u.test(token) || !Number.isSafeInteger(n)) undefinedToken ??= token;
      return { slot: -1, constant: n };
    });
    const arg = (i: number) => resolved[i] ?? { slot: -1, constant: 0 };
    return {
      source,
      op,
      code: OP_CODES.get(op) ?? -1,
      undefinedToken,
      invalid: !op || tokens.length < (FORMULA_ARGS[op] ?? Infinity),
      slot0: arg(0).slot,
      slot1: arg(1).slot,
      slot2: arg(2).slot,
      const0: arg(0).constant,
      const1: arg(1).constant,
      const2: arg(2).constant,
    };
  };
  const entry = ([key, fmla]: readonly string[]) => {
    const formula = compile(fmla!);
    // Guides used to live in a plain object, where assigning "__proto__" was ignored and the name stayed undefined.
    // Evaluate it as before, but give it no slot so that references to it are still rejected.
    return { key: key!, formula, slot: key === "__proto__" ? -1 : slot(key!) };
  };
  const adjustmentFormulas = def.adjustments.map(entry);
  const guideFormulas = def.guides.map(entry);
  const result = {
    adjustments: def.adjustments.map((a) => [...a]),
    guides: def.guides.map((g) => [...g]),
    slots,
    adjustmentFormulas,
    guideFormulas,
  };
  compiledGuides.set(def, result);
  return result;
}

function sameEntries(a: readonly (readonly string[])[], b: readonly (readonly string[])[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i]![0] !== b[i]![0] || a[i]![1] !== b[i]![1]) return false;
  return true;
}

export function geometryGuideValues(
  def: GuideSource,
  width: number,
  height: number,
  adjustments: Readonly<Record<string, number>> = {},
  name = "custom",
): (token: string | undefined) => number {
  const compiled = compileGuides(def);
  const w = Math.max(0, width),
    h = Math.max(0, height),
    ss = Math.min(w, h);
  const vars = new Float64Array(compiled.slots.size);
  vars.set([w, h, 0, 0, w, h, w / 2, h / 2, ss, Math.max(w, h)]);
  let i = 10;
  for (const d of DIVISORS) {
    vars[i++] = w / d;
    vars[i++] = h / d;
    vars[i++] = ss / d;
  }
  for (const d of [2, 4, 8]) for (let n = 1; n < d; n++) vars[i++] = (FULL * n) / d;
  const formula = (f: CompiledFormula): number => {
    if (f.undefinedToken !== undefined) throw new OperationError("invalid-geometry", `Undefined shape guide: ${name}.${f.undefinedToken}`);
    const x = f.slot0 >= 0 ? vars[f.slot0]! : f.const0,
      y = f.slot1 >= 0 ? vars[f.slot1]! : f.const1,
      z = f.slot2 >= 0 ? vars[f.slot2]! : f.const2;
    // Some standard presets have extra trailing 0 arguments. Use only the arguments the operator needs, as before.
    if (f.invalid) throw new OperationError("invalid-geometry", `Invalid shape guide formula argument: ${name}.${f.source}`);
    switch (f.code) {
      case 0: // val
        return x;
      case 1: // +-
        return x + y - z;
      case 2: // */
        return y === 0 || z === 0 ? 0 : (x * y) / z;
      case 3: // +/
        return z === 0 ? 0 : (x + y) / z;
      case 4: // ?:
        return x > 0 ? y : z;
      case 5: // abs
        return Math.abs(x);
      case 6: // at2
        return Math.atan2(y, x) / RAD;
      case 7: // cat2
        return x * Math.cos(Math.atan2(z, y));
      case 8: // sat2
        return x * Math.sin(Math.atan2(z, y));
      case 9: // cos
        return x * Math.cos(y * RAD);
      case 10: // sin
        return x * Math.sin(y * RAD);
      case 11: // tan
        return x * Math.tan(y * RAD);
      case 12: // min
        return Math.min(x, y);
      case 13: // max
        return Math.max(x, y);
      case 14: // mod
        return Math.hypot(x, y, z);
      case 15: // pin
        return Math.max(x, Math.min(y, z));
      case 16: // sqrt
        return Math.sqrt(Math.max(0, x));
      default:
        throw new OperationError("invalid-geometry", `Unsupported shape guide formula: ${f.op}`);
    }
  };
  const set = (key: string, slot: number, result: number) => {
    if (!Number.isFinite(result)) throw new OperationError("invalid-geometry", `Nonfinite shape guide: ${name}.${key}`);
    if (slot >= 0) vars[slot] = result;
  };
  for (const { key, slot, formula: f } of compiled.adjustmentFormulas)
    set(key, slot, Object.hasOwn(adjustments, key) ? adjustments[key]! : formula(f));
  for (const { key, slot, formula: f } of compiled.guideFormulas) set(key, slot, formula(f));
  const slots = compiled.slots;
  return (s: string | undefined): number => {
    if (s === undefined) return 0;
    const at = slots.get(s);
    if (at !== undefined) return vars[at]!;
    const n = Number(s);
    if (!/^[+-]?\d+$/u.test(s) || !Number.isSafeInteger(n))
      throw new OperationError("invalid-geometry", `Undefined shape guide: ${name}.${s}`);
    return n;
  };
}
