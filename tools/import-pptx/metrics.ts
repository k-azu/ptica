export function distribution(values: number[]) {
  if (!values.length || values.some((value) => !Number.isFinite(value) || value < 0)) throw new Error("計測値が空または不正です");
  const sorted = values.toSorted((a, b) => a - b);
  const percentile = (p: number) => sorted[Math.ceil(sorted.length * p) - 1]!;
  return { p50: percentile(0.5), p95: percentile(0.95), max: sorted.at(-1)! };
}

export function assertBudget(
  samples: number,
  coldP95: number,
  warmP95: number,
  limit: number,
  peakRss: number | null,
  rssLimit: number,
): void {
  if (!Number.isSafeInteger(samples) || samples < 30) throw new Error("合否判定には30回以上の測定が必要です");
  if (![coldP95, warmP95, limit, rssLimit].every((value) => Number.isFinite(value) && value >= 0))
    throw new Error("性能予算または測定値が不正です");
  if (coldP95 > limit || warmP95 > limit) throw new Error(`P0読込時間が予算${limit}msを超えています`);
  if (peakRss !== null && (!Number.isFinite(peakRss) || peakRss > rssLimit))
    throw new Error(`プロセス最大RSSが予算${rssLimit}MiBを超えています`);
}
