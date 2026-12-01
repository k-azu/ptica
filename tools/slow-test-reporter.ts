// Vitest reporter that lists tests using more than a fifth of their timeout. Concurrent checks on one machine slowed
// tests about five times, so these are the tests likely to time out. The list never fails the run.
// Registered in vitest.config.ts; tools/harness/check.ts prints the list after a successful full check.
import { relative } from "node:path";
import type { Reporter, TestCase } from "vitest/node";

export const SLOW_TEST_HEADER = "Tests using more than a fifth of their timeout (report only):";
const SHARE = 0.2;

export interface TestTiming {
  name: string;
  file: string;
  duration: number;
  timeout: number;
}

/** Tests above a fifth of their timeout, slowest first relative to their timeout. */
export function slowTests(timings: readonly TestTiming[]): TestTiming[] {
  return timings
    .filter((t) => t.timeout > 0 && t.duration > t.timeout * SHARE)
    .sort((a, b) => b.duration / b.timeout - a.duration / a.timeout || a.file.localeCompare(b.file));
}

const seconds = (ms: number) => `${(ms / 1000).toFixed(1)} s`;
export function slowTestReport(slow: readonly TestTiming[]): string {
  if (!slow.length) return "";
  return [SLOW_TEST_HEADER, ...slow.map((t) => `  ${seconds(t.duration)} of ${seconds(t.timeout)}  ${t.file} > ${t.name}`)].join("\n");
}

/** The report section of a log written with this reporter, or an empty string. */
export function slowTestSection(log: string): string {
  const start = log.lastIndexOf(SLOW_TEST_HEADER);
  if (start < 0) return "";
  const lines = log.slice(start).split("\n");
  const end = lines.findIndex((line, i) => i > 0 && !line.startsWith("  "));
  return lines.slice(0, end < 0 ? undefined : end).join("\n");
}

export default class SlowTestReporter implements Reporter {
  #timings: TestTiming[] = [];

  onTestCaseResult(testCase: TestCase): void {
    const duration = testCase.diagnostic()?.duration;
    const timeout = testCase.options.timeout;
    if (duration === undefined || timeout === undefined) return;
    this.#timings.push({ name: testCase.fullName, file: relative(process.cwd(), testCase.module.moduleId), duration, timeout });
  }

  onTestRunEnd(): void {
    const slow = slowTests(this.#timings);
    if (!slow.length) return;
    console.log(`\n${slowTestReport(slow)}`);
    if (process.env.CI)
      for (const t of slow)
        console.log(`::warning title=Slow test (${seconds(t.duration)} of ${seconds(t.timeout)})::${t.file} > ${t.name}`);
  }
}
