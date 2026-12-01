import { expect, it } from "vitest";
import { compareCorpus } from "./corpus-baseline.ts";

it("rejects a changed document even when counts and diagnostics are identical", () => {
  const original = { result: "ok", content: "original", slides: 1, elements: 2 };
  const compare = (actual: Record<string, typeof original>) => compareCorpus({ a: original }, actual, (key) => key).failures;
  expect(compare({ a: original })).toEqual([]);
  expect(compare({ a: { ...original, content: "different text" } })).toContain("a: imported document digest changed");
  expect(compare({ b: original })).toEqual(["a: missing from the checked inputs", "b: missing from the baseline"]);
  expect(compare({})).toContain("No corpus inputs were checked.");
});
