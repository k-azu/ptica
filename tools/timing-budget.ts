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
    assert.ok(within, `${label}が${limitMs}ms以内（実測 ${value}ms）`);
    return;
  }
  const summary = process.env.GITHUB_STEP_SUMMARY;
  if (summary) {
    if (!headerWritten) appendFileSync(summary, "\n| 処理時間（記録のみ） | 実測 | 予算 |\n| --- | ---: | ---: |\n");
    headerWritten = true;
    appendFileSync(summary, `| ${label} | ${value}ms | ${within ? "" : "超過 "}${limitMs}ms |\n`);
  }
  // 合否に使わないが、予算を超えたことはCIの画面で見えるようにする。
  if (!within) console.log(`::warning title=処理時間の予算を超過（CIでは記録のみ）::${label}: ${value}ms（予算 ${limitMs}ms）`);
  else console.log(`処理時間: ${label} ${value}ms（予算 ${limitMs}ms）`);
}
