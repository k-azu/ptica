import type { Judgement, KnownDifference } from "./known-differences.ts";

export interface ReferencePolicy {
  kind: "desktop" | "pdf" | "web" | "pipeline";
  label: string;
  required: boolean;
}

export function referencePolicy(value = "desktop"): ReferencePolicy {
  if (value === "desktop") return { kind: "desktop", label: "Desktop PowerPoint slide PNG and PDF", required: true };
  if (value === "pdf") return { kind: "pdf", label: "Reference PDF (print layout)", required: true };
  if (value === "web") return { kind: "web", label: "PowerPoint for the web PDF (advisory)", required: false };
  throw new Error(`Unknown reference "${value}". Select desktop, pdf or web.`);
}

export function checkReferenceFormat(policy: ReferencePolicy, directory: boolean): void {
  if (directory !== (policy.kind === "desktop")) {
    throw new Error(
      "Desktop comparisons require the PowerPoint export directory for the exact PPTX. For a PDF file, select --reference pdf or web.",
    );
  }
}

export function comparisonExitCode(passed: boolean, policy: ReferencePolicy): number {
  return policy.required && !passed ? 1 : 0;
}

/** The records describe differences from desktop PowerPoint. */
export function applicableRecords(policy: ReferencePolicy, known: KnownDifference[]): KnownDifference[] {
  return policy.kind === "desktop" ? known : [];
}

export type Verdict = "matched" | "known-differences" | "different" | "font-substitution";

export function visualVerdict(policy: ReferencePolicy, matched: boolean, missingFonts: string[], judgement: Judgement): Verdict {
  if ((policy.kind === "desktop" || policy.kind === "pdf") && missingFonts.length) return "font-substitution";
  if (judgement.unexpected.length || judgement.worse.length || judgement.resolved.length) return "different";
  if (matched) return "matched";
  return judgement.accepted.length ? "known-differences" : "different";
}

export const verdictPasses = (verdict: Verdict) => verdict === "matched" || verdict === "known-differences";
