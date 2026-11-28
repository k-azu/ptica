import { checks as browserChecks } from "./browser/registry.ts";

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
  "import-pptx-package-check": "C",
  "import-pptx-convert-check": "C",
  "import-pptx-corpus-check": "C",
  "public-pairs-check": "C",
  "import-pptx-perf": "C",
  "import-pptx-package-perf": "C",
  "import-pptx-convert-perf": "C",
  "import-pptx-visual": "C",
  "test:powerpoint": "C",
  "test:powerpoint-media": "C",
  "visual:web": "C",
} as const;

export const checks: Record<string, "A" | "C"> = {
  ...Object.fromEntries(Object.entries(browserChecks).map(([name, check]) => [`browser-check ${name}`, check.place])),
  ...standaloneChecks,
};
