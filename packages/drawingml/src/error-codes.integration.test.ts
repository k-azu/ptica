// A host or an extension branches on the code of an error from drawingml, not on its message. Each error below was a
// SyntaxError, a RangeError or a plain Error before.
import { chartFromTsv } from "@ptica/drawingml/chart";
import { type SmartArtCompositeLayout, smartArtCompositeFrames, validCompositeLayout } from "@ptica/drawingml/diagram";
import { geometryGuideValues, geometryOutline, type PresetDefinition, presetOutline } from "@ptica/drawingml/geometry";
import { expect, it } from "vitest";

const coded = (code: string) => expect.objectContaining({ name: "OperationError", code });
const frame = { x: 0, y: 0, cx: 1000, cy: 1000, rot: 0, flipH: false, flipV: false };

it.each([
  ["a table without a header row", "x", "bar"],
  ["an X column without its Y column", "項目(XY)\t甲 X\n1\t1", "scatter"],
  ["an empty cell in an X and Y table", "項目(XY)\t甲 X\t甲 Y\n1\t\t2", "scatter"],
  ["an empty cell", "項目\t系列\nA\t", "bar"],
] as const)("refuses %s with invalid-chart-data", (_, text, kind) => {
  expect(() => chartFromTsv(text, kind)).toThrow(coded("invalid-chart-data"));
});

function layout(constraints: SmartArtCompositeLayout["variants"][number]["constraints"]): SmartArtCompositeLayout {
  return { maxChildren: 1, variants: [{ count: 1, aspect: 1, constraints, slots: [{ shape: "a", text: "a" }] }] };
}
const size = [
  { target: "a", type: "w", reference: "w", factor: 1 },
  { target: "a", type: "h", reference: "h", factor: 1 },
] as const;

it.each([
  ["an item count without a variant", layout([...size, { target: "a", type: "l", reference: "w", factor: 0 }]), 2],
  ["two constraints on one position", layout([...size, ...size]), 1],
  ["a node without a size", layout([{ target: "a", type: "l", reference: "w", factor: 0 }]), 1],
  ["a node without a position", layout([...size]), 1],
])("refuses %s with unsupported-smartart-layout", (_, definition, count) => {
  expect(() => smartArtCompositeFrames(definition, count, frame)).toThrow(coded("unsupported-smartart-layout"));
  if (count === 1) expect(validCompositeLayout(definition, count, frame)).toBe(false);
});

function definition(edit: Partial<PresetDefinition>): PresetDefinition {
  return { adjustments: [], guides: [], handles: [], rect: [], connections: [], paths: [], ...edit };
}

it.each([
  ["a guide that names no guide", () => geometryGuideValues(definition({ guides: [["g", "val missing"]] }), 100, 100)],
  ["a formula without its arguments", () => geometryGuideValues(definition({ guides: [["g", "+-"]] }), 100, 100)],
  ["a guide that is not finite", () => geometryGuideValues(definition({ adjustments: [["adj", "val 0"]] }), 100, 100, { adj: Infinity })],
  ["a reference to no guide", () => geometryGuideValues(definition({}), 100, 100)("missing")],
  ["an unknown path command", () => geometryOutline(definition({ paths: [{ commands: [["jumpTo", "0", "0"]] }] }), 100, 100)],
  ["coordinates that are not finite", () => presetOutline("rect", Infinity, 100)],
])("refuses %s with invalid-geometry", (_, evaluate) => {
  expect(evaluate).toThrow(coded("invalid-geometry"));
});
