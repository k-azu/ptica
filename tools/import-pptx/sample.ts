import { readFileSync } from "node:fs";
import { type Mode, probe } from "./probe.ts";

// プロセスごとに初回と2回目を測り、JITとGCを共有した測定だけに偏らせない。
const bytes = readFileSync(process.argv[2]!);
const mode = process.argv[3] as Mode;
const baselineRssMiB = process.memoryUsage().rss / 1024 / 1024;
const cold = probe(bytes, mode);
const warm = probe(bytes, mode);
if (JSON.stringify(cold.inventory) !== JSON.stringify(warm.inventory)) throw new Error("初回と再実行の読み取り結果が一致しません");
console.log(
  JSON.stringify({
    cold: cold.timing,
    warm: warm.timing,
    baselineRssMiB,
    peakRssMiB: process.resourceUsage().maxRSS / 1024,
  }),
);
