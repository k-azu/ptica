export interface Outcome {
  result: string;
  slides?: number;
  elements?: number;
  diagnostics?: Record<string, number>;
  content?: string;
}

// This baseline records Ptica's previously reviewed interpretation of each pinned input.
export function compareCorpus(baseline: Record<string, Outcome>, actual: Record<string, Outcome>, name: (sha: string) => string) {
  const failures: string[] = [];
  const improvements: string[] = [];
  if (!Object.keys(actual).length) failures.push("No corpus inputs were checked.");
  for (const sha of new Set([...Object.keys(baseline), ...Object.keys(actual)])) {
    const before = baseline[sha],
      now = actual[sha];
    const file = name(sha);
    if (!before || !now) {
      failures.push(`${file}: missing from the ${before ? "checked inputs" : "baseline"}`);
      continue;
    }
    if (now.result === "crash" || now.result === "nondeterministic") {
      failures.push(`${file}: ${now.result}`);
      continue;
    }
    if (before.result !== now.result) {
      (now.result === "ok" ? improvements : failures).push(`${file}: ${before.result} -> ${now.result}`);
      continue;
    }
    if (now.result !== "ok") continue;
    if (!before.content || before.content !== now.content) failures.push(`${file}: imported document digest changed`);
    if (before.slides !== now.slides || before.elements !== now.elements) failures.push(`${file}: slide or element count changed`);
    for (const code of new Set([...Object.keys(before.diagnostics ?? {}), ...Object.keys(now.diagnostics ?? {})])) {
      const a = before.diagnostics?.[code] ?? 0,
        b = now.diagnostics?.[code] ?? 0;
      if (a !== b) (b > a ? failures : improvements).push(`${file}: ${code} ${a} -> ${b}`);
    }
  }
  return { failures, improvements };
}
