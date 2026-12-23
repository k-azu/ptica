// Aggregate independent trials per task. Unavailable infrastructure has its own denominator.
import type { Task } from "./tasks.ts";

type Trial = {
  task: Task;
  status: string;
  firstPassingCall?: number | null;
  unexpectedToolErrors?: number;
  graderErrors?: number;
  editItems?: number;
  helpBytes?: number;
  calls: unknown[];
};
function median(values: number[]) {
  if (!values.length) return null;
  values.sort((a, b) => a - b);
  const mid = Math.floor(values.length / 2);
  return values.length % 2 ? values[mid]! : (values[mid - 1]! + values[mid]!) / 2;
}
/** The 95% Wilson score interval for a pass rate, which stays inside [0, 1] and is meaningful for a few trials. */
export function wilsonInterval(passed: number, trials: number): [number, number] | null {
  if (!trials) return null;
  const z = 1.959963984540054;
  const p = passed / trials;
  const center = (p + (z * z) / (2 * trials)) / (1 + (z * z) / trials);
  const half = (z / (1 + (z * z) / trials)) * Math.sqrt((p * (1 - p)) / trials + (z * z) / (4 * trials * trials));
  return [Math.max(0, center - half), Math.min(1, center + half)];
}

export function summarize(results: Trial[]) {
  return Array.from(new Set(results.map((r) => r.task)), (task) => {
    const attempts = results.filter((r) => r.task === task);
    const measured = attempts.filter((r) => r.status !== "infrastructure-error");
    const withPassingDocument = measured.filter((r) => r.firstPassingCall != null);
    const passed = measured.filter((r) => r.status === "passed");
    return {
      task,
      attempts: attempts.length,
      evaluated: measured.length,
      withPassingDocument: withPassingDocument.length,
      passed: passed.length,
      failed: measured.length - passed.length,
      infrastructureErrors: attempts.length - measured.length,
      passRate: measured.length ? passed.length / measured.length : null,
      passRateInterval: wilsonInterval(passed.length, measured.length),
      medianCalls: median(measured.map((r) => r.calls.length)),
      medianEditItems: median(measured.flatMap((r) => (r.editItems === undefined ? [] : [r.editItems]))),
      medianHelpBytes: median(measured.flatMap((r) => (r.helpBytes === undefined ? [] : [r.helpBytes]))),
      medianFirstPassingCallOnSuccess: median(passed.flatMap((r) => (r.firstPassingCall ? [r.firstPassingCall] : []))),
      unexpectedToolErrors: measured.reduce((n, r) => n + (r.unexpectedToolErrors ?? 0), 0),
      graderErrors: measured.reduce((n, r) => n + (r.graderErrors ?? 0), 0),
    };
  });
}

/** The edits that an edit_deck call sends, and whether it adds them to an earlier change. */
export function sentEdits(name: string, args: unknown): { edits: unknown[]; continues: boolean } | undefined {
  if (name !== "edit_deck" || !args || typeof args !== "object") return undefined;
  return {
    edits: "edits" in args && Array.isArray(args.edits) ? args.edits : [],
    continues: "changeId" in args && typeof args.changeId === "string",
  };
}

export type Call = {
  editItems?: number;
  editTypes?: string[];
  /** The call added its edits to an earlier change. */
  continues?: boolean;
  helpBytes?: number;
  name: string;
  error?: string;
  /** The change that the call made or added to. */
  change?: string;
  /** What the document lacks after the call. */
  issues?: string[];
  event?: "human-conflict";
};
// Some user requests ask for a way of working as well as a final document.
export function protocolIssues(task: Task, calls: Call[]) {
  const last = calls.findLastIndex((call) => call.change !== undefined);
  return task === "concurrent-notes" && !calls.slice(0, Math.max(0, last)).some((call) => call.event === "human-conflict")
    ? ["The actor did not recover from the conflict with the user's edit."]
    : [];
}
