import { afterEach, expect, it, vi } from "vitest";
import type { TestCase } from "vitest/node";
import SlowTestReporter, {
  SLOW_TEST_HEADER,
  slowTestAnnotations,
  slowTestReport,
  slowTestSection,
  slowTests,
} from "../../tools/slow-test-reporter.ts";

const timing = (name: string, duration: number, timeout = 5000) => ({
  name,
  file: "packages/a/src/a.integration.test.ts",
  duration,
  timeout,
});

afterEach(() => {
  vi.restoreAllMocks();
});

it("lists tests above a fifth of their own timeout, closest to the timeout first", () => {
  const slow = slowTests([
    timing("fast", 900),
    timing("at limit", 1000),
    timing("over", 1500),
    timing("explicit", 2900, 15_000),
    timing("explicit over", 6000, 15_000),
  ]);
  expect(slow.map((t) => t.name)).toEqual(["explicit over", "over"]);
  expect(slowTests([timing("no timeout", 9000, 0)])).toEqual([]);
});

it("formats the report and finds it again in a check log", () => {
  const report = slowTestReport(slowTests([timing("over", 1049)]));
  expect(report).toBe(`${SLOW_TEST_HEADER}\n  1.05 s of 5.00 s (21%)  packages/a/src/a.integration.test.ts > over`);
  expect(slowTestReport([])).toBe("");
  const log = `\n$ pnpm test\n Test Files  1 passed (1)\n\n${report}\n\n$ pnpm check-licenses\nok MIT x\n`;
  expect(slowTestSection(log)).toBe(report);
  expect(slowTestSection("$ pnpm test\n Test Files  1 passed (1)\n")).toBe("");
});

it("turns the report into escaped GitHub warnings", () => {
  const report = slowTestReport([{ name: "group > 50% done, next", file: "a,b:c.test.ts", duration: 1500, timeout: 5000 }]);
  expect(slowTestAnnotations(report)).toEqual([
    "::warning file=a%2Cb%3Ac.test.ts,title=Slow test (30%25 of its timeout)::group > 50%25 done, next took 1.50 s of 5.00 s",
  ]);
  expect(slowTestAnnotations("$ pnpm test")).toEqual([]);
});

it("prints the list only after a passing run and forgets earlier runs", () => {
  const log = vi.spyOn(console, "log").mockImplementation(() => {});
  const reporter = new SlowTestReporter();
  const testCase = (name: string, duration: number) =>
    ({
      fullName: name,
      options: { timeout: 5000 },
      module: { moduleId: `${process.cwd()}/a.test.ts` },
      diagnostic: () => ({ duration }),
    }) as unknown as TestCase;
  reporter.onTestRunStart();
  reporter.onTestCaseResult(testCase("first", 2000));
  reporter.onTestRunEnd([], [], "failed");
  expect(log).not.toHaveBeenCalled();
  reporter.onTestRunStart();
  reporter.onTestCaseResult(testCase("second", 3000));
  reporter.onTestRunEnd([], [], "passed");
  expect(log).toHaveBeenCalledTimes(1);
  expect(log.mock.calls[0]![0]).toContain("> second");
  expect(log.mock.calls[0]![0]).not.toContain("> first");
});
