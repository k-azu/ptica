import { mkdtempSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { timeBudget } from "../../tools/timing-budget.ts";

afterEach(() => vi.unstubAllEnvs());

it("CIでは超過しても失敗にせず、サマリーに記録して警告を出す", () => {
  const summary = join(mkdtempSync(join(tmpdir(), "ptica-budget-")), "summary.md");
  vi.stubEnv("CI", "true");
  vi.stubEnv("GITHUB_STEP_SUMMARY", summary);
  const log = vi.spyOn(console, "log").mockImplementation(() => {});
  try {
    expect(() => timeBudget("入力", 20, 16.7)).not.toThrow();
    timeBudget("同期", 1, 1500);
    expect(readFileSync(summary, "utf8")).toContain("| 入力 | 20ms | over 16.7ms |");
    expect(readFileSync(summary, "utf8")).toContain("| 同期 | 1ms | 1500ms |");
    expect(log.mock.calls[0]![0]).toMatch(/^::warning /);
  } finally {
    log.mockRestore();
  }
});
