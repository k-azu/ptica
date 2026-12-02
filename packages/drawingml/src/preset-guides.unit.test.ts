import { expect, it } from "vitest";
import { geometryGuideValues } from "./geometry.ts";

const def = (guides: string[][], adjustments: string[][] = []) => ({ guides, adjustments });

it("resolves each argument to the guide defined at that point, including names redefined later", () => {
  const value = geometryGuideValues(
    def(
      [
        ["before", "+- a 1 0"],
        ["a", "val 10"],
        ["after", "+- a 1 0"],
        ["w", "val 7"],
        ["width", "val w"],
      ],
      [["a", "val 2"]],
    ),
    100,
    50,
  );
  expect([value("before"), value("a"), value("after"), value("w"), value("width"), value("hc"), value("12")]).toEqual([
    3, 10, 11, 7, 7, 50, 12,
  ]);
});

it("reports the same errors in the same order as interpreting the formulas", () => {
  expect(() =>
    geometryGuideValues(
      def([
        ["x", "+- later 0 0"],
        ["later", "val 1"],
      ]),
      10,
      10,
      {},
      "shape",
    ),
  ).toThrow("Undefined shape guide: shape.later");
  // An undefined argument is reported before a missing argument.
  expect(() => geometryGuideValues(def([["x", "+- missing 0"]]), 10, 10, {}, "shape")).toThrow("Undefined shape guide: shape.missing");
  expect(() => geometryGuideValues(def([["x", "+- 1 0"]]), 10, 10, {}, "shape")).toThrow(
    "Invalid shape guide formula argument: shape.+- 1 0",
  );
  expect(() => geometryGuideValues(def([["x", "unknown 1 2 3"]]), 10, 10, {}, "shape")).toThrow("Invalid shape guide formula argument");
  expect(() => geometryGuideValues(def([], [["adj", "val 1"]]), 10, 10, { adj: Number.POSITIVE_INFINITY }, "shape")).toThrow(
    "Nonfinite shape guide: shape.adj",
  );
  // A supplied adjustment replaces its default formula, so the default is not evaluated.
  expect(geometryGuideValues(def([], [["adj", "val missing"]]), 10, 10, { adj: 5 })("adj")).toBe(5);
  expect(() => geometryGuideValues(def([["x", "val 1"]]), 10, 10)("missing")).toThrow("Undefined shape guide: custom.missing");
});

it("uses the current formulas when a definition is edited in place", () => {
  const custom = def([["x", "val 1"]]);
  expect(geometryGuideValues(custom, 10, 10)("x")).toBe(1);
  custom.guides[0]![1] = "val 2";
  expect(geometryGuideValues(custom, 10, 10)("x")).toBe(2);
  custom.guides.push(["y", "+- x 1 0"]);
  expect(geometryGuideValues(custom, 10, 10)("y")).toBe(3);
});

it("gives every built-in guide its own value", () => {
  const w = 300,
    h = 120,
    ss = Math.min(w, h);
  const expected: Record<string, number> = { w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls: Math.max(w, h) };
  for (const d of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32])
    Object.assign(expected, { [`wd${d}`]: w / d, [`hd${d}`]: h / d, [`ssd${d}`]: ss / d });
  for (const d of [2, 4, 8]) for (let n = 1; n < d; n++) expected[`${n === 1 ? "" : n}cd${d}`] = (21600000 * n) / d;
  const value = geometryGuideValues(def([]), w, h);
  expect(Object.fromEntries(Object.keys(expected).map((name) => [name, value(name)]))).toEqual(expected);
});

it("keeps rejecting references to a guide named __proto__", () => {
  // Guides used to be stored in a plain object, which ignored this name.
  expect(() => geometryGuideValues(def([["__proto__", "val 1"]]), 10, 10)("__proto__")).toThrow("Undefined shape guide: custom.__proto__");
  expect(() =>
    geometryGuideValues(
      def([
        ["__proto__", "val 1"],
        ["x", "val __proto__"],
      ]),
      10,
      10,
      {},
      "shape",
    ),
  ).toThrow("Undefined shape guide: shape.__proto__");
  expect(() => geometryGuideValues(def([], [["__proto__", "val 1"]]), 10, 10)("__proto__")).toThrow("Undefined shape guide");
  // Its formula is still evaluated, so an invalid formula is still reported.
  expect(() => geometryGuideValues(def([["__proto__", "+- 1 0"]]), 10, 10)).toThrow("Invalid shape guide formula argument");
});
