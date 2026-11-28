import { afterEach, expect, it, vi } from "vitest";
import { timeBudget } from "../../tools/timing-budget.ts";

afterEach(() => vi.unstubAllEnvs());

it("手元では予算の超過を失敗にする", () => {
  vi.stubEnv("CI", "");
  expect(() => timeBudget("入力", 10, 16.7)).not.toThrow();
  expect(() => timeBudget("入力", 20, 16.7)).toThrow(/入力が16.7ms以内（実測 20ms）/);
});
