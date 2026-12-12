import { expect, it } from "vitest";
import { compareReports, formatComparison, type Report, signTest } from "./comparison.ts";

const run = (statuses: Record<string, string[]>, conditions: Record<string, unknown> = {}): Report => ({
  actor: "claude",
  model: "m",
  language: "en",
  skill: true,
  concurrency: 4,
  callLimit: 24,
  actorTimeoutMs: 180000,
  repetitions: 3,
  ...conditions,
  results: Object.entries(statuses).flatMap(([task, list]) =>
    list.map((status, i) => ({ task, attempt: i + 1, status, inputs: { definitions: "d", prompt: "p", fixture: "f" } })),
  ),
});

it("pairs each task's attempts and counts the changes in both directions", () => {
  const before = run({ chart: ["passed", "failed", "passed"], notes: ["failed", "failed", "infrastructure-error"] });
  const after = run({ chart: ["passed", "passed", "failed"], notes: ["passed", "failed", "passed"] });
  after.results[3]!.inputs!.prompt = "changed";
  const comparison = compareReports(before, after);
  expect(comparison.conditionDifferences).toEqual([]);
  expect(comparison.tasks).toEqual([
    { task: "chart", pairs: 3, bothPassed: 1, bothFailed: 0, regressions: 1, improvements: 1, unpaired: 0, changedInputs: [] },
    { task: "notes", pairs: 2, bothPassed: 0, bothFailed: 1, regressions: 0, improvements: 1, unpaired: 1, changedInputs: ["prompt"] },
  ]);
  expect(comparison.total).toMatchObject({ pairs: 5, regressions: 1, improvements: 2, unpaired: 1 });
  expect(comparison.pValue).toBe(1);
  expect(formatComparison(comparison)).toContain("total\t5\t1\t1\t1\t2\t1\t-");
});

it("compares only the main solution of a reference run, not its variants", () => {
  const before = run({ chart: ["passed"] });
  const after = run({ chart: ["passed"] });
  after.results.push({ task: "chart", attempt: 1, status: "failed", variant: "covers-heading" });
  expect(compareReports(before, after).total).toMatchObject({ pairs: 1, bothPassed: 1, regressions: 0 });
});

it("reports runs without a measured pair as not comparable rather than in agreement", () => {
  const comparison = compareReports(run({ chart: ["passed"] }), run({ notes: ["passed"] }));
  expect(comparison.total).toMatchObject({ pairs: 0, unpaired: 2 });
  expect(formatComparison(comparison)).toMatch(/No measured pairs: .* cannot be compared\.$/u);
  const lost = compareReports(run({ chart: ["passed"] }), run({ chart: ["infrastructure-error"] }));
  expect(formatComparison(lost)).toMatch(/No measured pairs/u);
});

it("reports runs with different conditions as not comparable", () => {
  const comparison = compareReports(run({ chart: ["passed"] }), run({ chart: ["passed"] }, { language: "ja", concurrency: 1 }));
  expect(comparison.conditionDifferences).toEqual(['language: "en" → "ja"', "concurrency: 4 → 1"]);
  expect(formatComparison(comparison)).toMatch(/^The runs are not comparable/);
});

it("computes the exact two-sided sign test", () => {
  expect(signTest(0, 0)).toBeNull();
  expect(signTest(0, 6)).toBeCloseTo(0.03125);
  expect(signTest(6, 0)).toBeCloseTo(0.03125);
  expect(signTest(2, 8)).toBeCloseTo(0.109375);
  expect(signTest(3, 3)).toBe(1);
  // Large balanced and unbalanced samples, where 0.5 ** n alone would round to zero. Exact values from rational arithmetic.
  expect(signTest(540, 540)).toBe(1);
  expect(signTest(500, 600)).toBeCloseTo(0.0028195449914364275, 12);
  expect(signTest(0, 1200)).toBe(0);
});
