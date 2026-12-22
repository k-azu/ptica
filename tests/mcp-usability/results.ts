// Aggregate independent trials per task. Unavailable infrastructure has its own denominator.
import type { Task } from "./tasks.ts";

type Trial = {
  task: Task;
  status: string;
  firstPassingCall?: number | null;
  reportedProposal?: string | null;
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

export function reviewProposal(pending: readonly string[], answer: string, earlier?: string) {
  // A standalone final ID takes precedence over earlier drafts mentioned in the answer.
  const last = answer
    .trim()
    .split(/\r?\n/)
    .at(-1)
    ?.trim()
    .replace(/^(`|\*\*)(.+)\1$/, "$2");
  if (last && /^p\d+$/.test(last)) return pending.includes(last) ? last : undefined;
  const mentions = [...new Set(answer.match(/\bp\d+\b/g) ?? [])];
  // Only pending proposals can be reviewed. The request itself may name a draft that has been replaced since, or an approved one.
  let reviewable = mentions.filter((id) => pending.includes(id));
  // A task may ask the actor to report on the still pending proposal of an earlier request. Naming it is not a second recommendation.
  if (reviewable.length > 1 && earlier) reviewable = reviewable.filter((id) => id !== earlier);
  if (mentions.length) return reviewable.length === 1 ? reviewable[0] : undefined;
  return pending.length === 1 ? pending[0] : undefined;
}

/** The edits that a propose_edits call sends, shared ones first and then each alternative's own, and whether it revises. */
export function proposedEdits(name: string, args: unknown): { edits: unknown[]; revision: boolean } | undefined {
  if (name !== "propose_edits" || !args || typeof args !== "object") return undefined;
  const list = (value: unknown) =>
    value && typeof value === "object" && "edits" in value && Array.isArray(value.edits) ? value.edits : [];
  const variants = "variants" in args && Array.isArray(args.variants) ? args.variants : [];
  return { edits: [...list(args), ...variants.flatMap(list)], revision: "proposalId" in args && typeof args.proposalId === "string" };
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
    if (accepted < 0) return [...issues, "The requested rename was not approved."];
    if (final <= accepted) issues.push("A distinct pending follow-up is required after approval.");
    if (!calls.slice(accepted + 1, final <= accepted ? calls.length : final).some((c) => c.event === "rendered-approval"))
      issues.push("The approved slide was not rendered before the final proposal.");
  }
  return issues;
}
