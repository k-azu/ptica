// Compare two evaluation reports trial by trial. A task's attempt n in one run is paired with attempt n in the other.

type Inputs = { definitions?: string; prompt?: string; fixture?: string };
type Result = { task: string; attempt: number; status: string; variant?: string; inputs?: Inputs };
export type Report = Record<string, unknown> & { results: Result[] };

/** The conditions that must match for the pass rates of two runs to be comparable. */
const CONDITIONS = ["actor", "model", "language", "skill", "concurrency", "callLimit", "actorTimeoutMs", "repetitions"] as const;
/** Recorded with each run; a difference is reported but does not by itself make the runs incomparable. */
const CONTEXT = ["cliVersion", "nodeVersion", "skillSha256"] as const;

export type TaskComparison = {
  task: string;
  pairs: number;
  bothPassed: number;
  bothFailed: number;
  /** Passed in the first run and failed in the second. */
  regressions: number;
  /** Failed in the first run and passed in the second. */
  improvements: number;
  /** Attempts without a measured result in either run. */
  unpaired: number;
  /** Inputs that differ between the paired trials: the tool definitions, the prompt or the fixture. */
  changedInputs: string[];
};

export type Comparison = {
  conditionDifferences: string[];
  contextDifferences: string[];
  tasks: TaskComparison[];
  total: Omit<TaskComparison, "task" | "changedInputs">;
  /** The two-sided exact sign test (McNemar) on the discordant pairs of all tasks, or null without any. */
  pValue: number | null;
};

/** The exact two-sided binomial probability of a split at least as uneven as b against c, with p = 1/2. */
export function signTest(b: number, c: number): number | null {
  const n = b + c;
  if (!n) return null;
  // Sum the terms in log space. 0.5 ** n alone rounds to zero from 1,075 pairs on.
  let logTerm = -n * Math.LN2;
  let logTail = Number.NEGATIVE_INFINITY;
  for (let k = 0; k <= Math.min(b, c); k++) {
    const high = Math.max(logTail, logTerm);
    logTail = high + Math.log(Math.exp(logTail - high) + Math.exp(logTerm - high));
    logTerm += Math.log(n - k) - Math.log(k + 1);
  }
  return Math.min(1, 2 * Math.exp(logTail));
}

const measured = (r: Result | undefined) => r !== undefined && r.status !== "infrastructure-error";

export function compareReports(before: Report, after: Report): Comparison {
  // A reference run's variants check the graders. Compare only the trials of the request itself.
  before = { ...before, results: before.results.filter((r) => !r.variant) };
  after = { ...after, results: after.results.filter((r) => !r.variant) };
  const describe = (key: string) => `${key}: ${JSON.stringify(before[key] ?? null)} → ${JSON.stringify(after[key] ?? null)}`;
  const differs = (key: string) => JSON.stringify(before[key] ?? null) !== JSON.stringify(after[key] ?? null);
  const tasks = [...new Set([...before.results, ...after.results].map((r) => r.task))];
  const comparisons = tasks.map((task): TaskComparison => {
    const attempts = [...new Set([...before.results, ...after.results].filter((r) => r.task === task).map((r) => r.attempt))];
    const counts = { pairs: 0, bothPassed: 0, bothFailed: 0, regressions: 0, improvements: 0, unpaired: 0 };
    const changed = new Set<string>();
    for (const attempt of attempts) {
      const a = before.results.find((r) => r.task === task && r.attempt === attempt);
      const b = after.results.find((r) => r.task === task && r.attempt === attempt);
      if (!measured(a) || !measured(b)) {
        counts.unpaired++;
        continue;
      }
      counts.pairs++;
      const passedBefore = a!.status === "passed",
        passedAfter = b!.status === "passed";
      if (passedBefore && passedAfter) counts.bothPassed++;
      else if (!passedBefore && !passedAfter) counts.bothFailed++;
      else if (passedBefore) counts.regressions++;
      else counts.improvements++;
      for (const key of ["definitions", "prompt", "fixture"] as const) if (a!.inputs?.[key] !== b!.inputs?.[key]) changed.add(key);
    }
    return { task, ...counts, changedInputs: [...changed] };
  });
  const total = { pairs: 0, bothPassed: 0, bothFailed: 0, regressions: 0, improvements: 0, unpaired: 0 };
  for (const c of comparisons) for (const key of Object.keys(total) as (keyof typeof total)[]) total[key] += c[key];
  return {
    conditionDifferences: CONDITIONS.filter(differs).map(describe),
    contextDifferences: CONTEXT.filter(differs).map(describe),
    tasks: comparisons,
    total,
    pValue: signTest(total.regressions, total.improvements),
  };
}

export function formatComparison(comparison: Comparison): string {
  const lines: string[] = [];
  if (comparison.conditionDifferences.length)
    lines.push("The runs are not comparable. Conditions differ:", ...comparison.conditionDifferences.map((d) => `  ${d}`), "");
  if (comparison.contextDifferences.length)
    lines.push("Recorded context differs:", ...comparison.contextDifferences.map((d) => `  ${d}`), "");
  lines.push("task\tpairs\tboth passed\tboth failed\tregressions\timprovements\tunpaired\tchanged inputs");
  for (const c of [...comparison.tasks, { task: "total", ...comparison.total, changedInputs: [] }])
    lines.push(
      [c.task, c.pairs, c.bothPassed, c.bothFailed, c.regressions, c.improvements, c.unpaired, c.changedInputs.join(", ") || "-"].join(
        "\t",
      ),
    );
  lines.push(
    "",
    comparison.total.pairs === 0
      ? "No measured pairs: the runs share no attempt with a result in both, so they cannot be compared."
      : comparison.pValue === null
        ? "No discordant pairs: the runs agree on every paired attempt."
        : `Exact sign test on the discordant pairs (${comparison.total.regressions} regressions, ${comparison.total.improvements} improvements): p = ${comparison.pValue.toPrecision(3)}`,
  );
  return lines.join("\n");
}
