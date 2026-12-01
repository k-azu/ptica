import { expect, it } from "vitest";
import { SLOW_TEST_HEADER, slowTestReport, slowTestSection, slowTests } from "../../tools/slow-test-reporter.ts";

const timing = (name: string, duration: number, timeout = 5000) => ({
  name,
  file: "packages/a/src/a.integration.test.ts",
  duration,
  timeout,
});

it("lists tests above a fifth of their own timeout, closest to the timeout first", () => {
  const slow = slowTests([
    timing("fast", 900),
    timing("at limit", 1000),
    timing("over", 1500),
    timing("explicit", 2900, 15_000),
    timing("explicit over", 4500, 15_000),
  ]);
  expect(slow.map((t) => t.name)).toEqual(["over", "explicit over"]);
  expect(slowTests([timing("no timeout", 9000, 0)])).toEqual([]);
});

it("formats the report and finds it again in a check log", () => {
  const report = slowTestReport(slowTests([timing("over", 1500)]));
  expect(report).toBe(`${SLOW_TEST_HEADER}\n  1.5 s of 5.0 s  packages/a/src/a.integration.test.ts > over`);
  expect(slowTestReport([])).toBe("");
  const log = `\n$ pnpm test\n Test Files  1 passed (1)\n\n${report}\n\n$ pnpm check-licenses\nok MIT x\n`;
  expect(slowTestSection(log)).toBe(report);
  expect(slowTestSection("$ pnpm test\n Test Files  1 passed (1)\n")).toBe("");
});
