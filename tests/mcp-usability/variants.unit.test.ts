import { expect, it } from "vitest";
import { tasks } from "./tasks.ts";
import { asExpected, variants } from "./variants.ts";

it("gives every task at least one mistake, with distinct variant names", () => {
  for (const task of tasks) {
    const names = variants[task].map((v) => v.name);
    expect(new Set(names).size, task).toBe(names.length);
    expect(
      variants[task].some((v) => v.expect === "fail"),
      task,
    ).toBe(true);
  }
});

it("expects a mistake to fail for its stated reason and everything else to pass", () => {
  const mistake = { name: "wrong", expect: "fail", issue: "Keep the image's proportions." } as const;
  const failed = (issues: string[]) => ({ status: "failed", issues });
  expect(asExpected({ status: "passed", issues: [] }, undefined)).toBe(true);
  expect(asExpected(failed(["x"]), undefined)).toBe(false);
  expect(asExpected({ status: "passed", issues: [] }, { name: "other", expect: "pass" })).toBe(true);
  expect(asExpected(failed(["Keep the image's proportions.", "MCP call limit exceeded."]), mistake)).toBe(true);
  // A mistake that fails for another reason does not show that the grader detects it.
  expect(asExpected(failed(["Place the image inside the slide."]), mistake)).toBe(false);
  expect(asExpected({ status: "passed", issues: [] }, mistake)).toBe(false);
  expect(asExpected({ status: "infrastructure-error" }, mistake)).toBe(false);
});
