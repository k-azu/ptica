// Vitest reporter that lists tests using more than a fifth of their timeout. Concurrent checks on one machine slowed
// tests about five times, so these are the tests likely to time out. The list never fails the run.
// Registered in vitest.config.ts. It prints the list only after a passing run, so that it never pushes failures out of
// the log excerpt that a failed check shows. tools/harness/check.ts prints the list after a successful full check and
// turns it into GitHub warnings in CI.
import { relative } from "node:path";
import type { Reporter, TestCase, TestModule } from "vitest/node";

export const SLOW_TEST_HEADER = "Tests using more than a fifth of their timeout (report only):";
const SHARE = 0.2;

export interface TestTiming {
  name: string;
  file: string;
  duration: number;
  timeout: number;
}

/** Tests above a fifth of their timeout, closest to their timeout first. */
export function slowTests(timings: readonly TestTiming[]): TestTiming[] {
  return timings
    .filter((t) => t.timeout > 0 && t.duration > t.timeout * SHARE)
    .sort((a, b) => b.duration / b.timeout - a.duration / a.timeout || a.file.localeCompare(b.file));
}

const seconds = (ms: number) => `${(ms / 1000).toFixed(2)} s`;
const share = (t: TestTiming) => `${Math.round((100 * t.duration) / t.timeout)}%`;
export function slowTestReport(slow: readonly TestTiming[]): string {
  if (!slow.length) return "";
  return [
    SLOW_TEST_HEADER,
    ...slow.map((t) => `  ${seconds(t.duration)} of ${seconds(t.timeout)} (${share(t)})  ${t.file} > ${t.name}`),
  ].join("\n");
}

/** The report section of a log written with this reporter, or an empty string. */
export function slowTestSection(log: string): string {
  const start = log.lastIndexOf(SLOW_TEST_HEADER);
  if (start < 0) return "";
  const lines = log.slice(start).split("\n");
  const end = lines.findIndex((line, i) => i > 0 && !line.startsWith("  "));
  return lines.slice(0, end < 0 ? undefined : end).join("\n");
}

/** GitHub Actions warning commands for the tests in a report section. */
export function slowTestAnnotations(section: string): string[] {
  const data = (value: string) => value.replaceAll("%", "%25").replaceAll("\r", "%0D").replaceAll("\n", "%0A");
  const property = (value: string) => data(value).replaceAll(":", "%3A").replaceAll(",", "%2C");
  const out: string[] = [];
  for (const line of section.split("\n")) {
    const match = /^ {2}(\S+ s) of (\S+ s) \((\d+%)\) {2}(.+?) > (.+)$/u.exec(line);
    if (!match) continue;
    const [, duration, timeout, percent, file, name] = match;
    out.push(
      `::warning file=${property(file!)},title=${property(`Slow test (${percent} of its timeout)`)}::${data(`${name} took ${duration} of ${timeout}`)}`,
    );
  }
  return out;
}

export default class SlowTestReporter implements Reporter {
  #timings: TestTiming[] = [];

  onTestRunStart(): void {
    this.#timings = [];
  }

  onTestCaseResult(testCase: TestCase): void {
    const duration = testCase.diagnostic()?.duration;
    const timeout = testCase.options.timeout;
    if (duration === undefined || timeout === undefined) return;
    this.#timings.push({ name: testCase.fullName, file: relative(process.cwd(), testCase.module.moduleId), duration, timeout });
  }

  onTestRunEnd(_modules: readonly TestModule[], _errors: readonly unknown[], reason: "passed" | "interrupted" | "failed"): void {
    if (reason !== "passed") return;
    const report = slowTestReport(slowTests(this.#timings));
    if (report) console.log(`\n${report}`);
  }
}
