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

export function visualVerdict(
  policy: ReferencePolicy,
  matched: boolean,
  missingFonts: string[],
): "matched" | "different" | "font-substitution" {
  if ((policy.kind === "desktop" || policy.kind === "pdf") && missingFonts.length) return "font-substitution";
  return matched ? "matched" : "different";
}
