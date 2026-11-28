import { checks as browserChecks } from "../tests/playwright/registry.ts";

// A runs in CI. C uses reference material, an external application, or a benchmark environment.
export const standaloneChecks = {
  check: "A",
  "validate-pptx": "A",
  "vscode:package": "A",
  "package-check": "A",
  "browser-check": "A",
  "core-retention-check": "A",
  "vscode:check": "A",
  "import-pptx-check": "C",
  "import-pptx-corpus-check": "C",
  "public-pairs-check": "C",
  "test:powerpoint": "C",
} as const;

export const checks: Record<string, "A" | "C"> = {
  ...Object.fromEntries(Object.entries(browserChecks).map(([name, check]) => [`browser-check ${name}`, check.place])),
  ...standaloneChecks,
};
