// Check timing limits locally and record measurements and overruns in CI.
// Browser and VS Code checks call timeBudget() with a measured duration in milliseconds.

import assert from "node:assert/strict";
import { appendFileSync } from "node:fs";

/** CIのジョブのサマリーに書いた表の見出し。ファイルごとに1回だけ書く。 */
let headerWritten = false;

/** value が limit 未満であることを、手元では合否に使い、CIでは記録と警告だけにする。 */
export function timeBudget(label: string, valueMs: number, limitMs: number): void {
  const value = Math.round(valueMs * 10) / 10;
  const within = valueMs < limitMs;
  if (!process.env.CI) {
    assert.ok(within, `${label} within ${limitMs} ms (measured ${value} ms)`);
    return;
  }
  const summary = process.env.GITHUB_STEP_SUMMARY;
  if (summary) {
    if (!headerWritten) appendFileSync(summary, "\n| Duration (recorded only) | Measured | Budget |\n| --- | ---: | ---: |\n");
    headerWritten = true;
    appendFileSync(summary, `| ${label} | ${value}ms | ${within ? "" : "over "}${limitMs}ms |\n`);
  }
  // 合否に使わないが、予算を超えたことはCIの画面で見えるようにする。
  if (!within) console.log(`::warning title=Duration budget exceeded (recorded only in CI)::${label}: ${value} ms (budget ${limitMs} ms)`);
  else console.log(`Duration: ${label} ${value} ms (budget ${limitMs} ms)`);
}
