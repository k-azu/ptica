// Aggregate independent trials per task. Unavailable infrastructure has its own denominator.
import type { Task } from "./tasks.ts";

type Trial = {
  task: Task;
  status: string;
  firstPassingCall?: number | null;
  reportedProposal?: string | null;
  unexpectedToolErrors?: number;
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
export function summarize(results: Trial[]) {
  return Array.from(new Set(results.map((r) => r.task)), (task) => {
    const attempts = results.filter((r) => r.task === task);
    const measured = attempts.filter((r) => r.status !== "infrastructure-error");
    const withPassingProposal = measured.filter((r) => r.firstPassingCall != null);
    const passed = measured.filter((r) => r.status === "passed");
    return {
      task,
      attempts: attempts.length,
      evaluated: measured.length,
      withPassingProposal: withPassingProposal.length,
      passingProposalWithoutReportedId: withPassingProposal.filter((r) => r.reportedProposal === null).length,
      passed: passed.length,
      failed: measured.length - passed.length,
      infrastructureErrors: attempts.length - measured.length,
      passRate: measured.length ? passed.length / measured.length : null,
      medianCalls: median(measured.map((r) => r.calls.length)),
      medianEditItems: median(measured.flatMap((r) => (r.editItems === undefined ? [] : [r.editItems]))),
      medianHelpBytes: median(measured.flatMap((r) => (r.helpBytes === undefined ? [] : [r.helpBytes]))),
      medianFirstPassingCallOnSuccess: median(passed.flatMap((r) => (r.firstPassingCall ? [r.firstPassingCall] : []))),
      unexpectedToolErrors: measured.reduce((n, r) => n + (r.unexpectedToolErrors ?? 0), 0),
    };
  });
}

export function reviewProposal(pending: readonly string[], recommended: string | undefined) {
  if (recommended !== undefined) return pending.includes(recommended) ? recommended : undefined;
  return pending.length === 1 ? pending[0] : undefined;
}

export type Call = {
  editItems?: number;
  editTypes?: string[];
  revision?: boolean;
  helpBytes?: number;
  name: string;
  error?: string;
  proposal?: string;
  issues?: string[];
  event?: "human-conflict" | "approved" | "rendered-approval" | "wrong-document";
};
// Some user requests specify a sequence as well as a final document.
export function protocolIssues(task: Task, calls: Call[], recommended: string | undefined) {
  const issues: string[] = [];
  const final = recommended ? calls.findIndex((c) => c.proposal === recommended) : -1;
  if (calls.some((c) => c.event === "wrong-document")) issues.push("A proposal was made in an unrelated document.");
  if (task === "concurrent-notes" && !calls.slice(0, Math.max(0, final)).some((c) => c.event === "human-conflict"))
    issues.push("The actor did not recover from a stale or conflicting proposal.");
  if (task === "after-approval") {
    const accepted = calls.findIndex((c) => c.event === "approved");
    if (accepted < 0 || final <= accepted) issues.push("A distinct pending follow-up is required after approval.");
    if (accepted >= 0) issues.push(...(calls[accepted]!.issues ?? []));
    if (accepted < 0 || !calls.slice(accepted + 1, Math.max(0, final)).some((c) => c.event === "rendered-approval"))
      issues.push("The approved slide was not rendered before the final proposal.");
  }
  return issues;
}
