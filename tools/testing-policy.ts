import { checks as browserChecks } from "./browser/registry.ts";

// AはCI、Cは資料・フォント・基準環境が必要な検証。ブラウザの分類はランナーと共有する。
export const standaloneChecks = {
  "package-check": "A",
  "browser-check": "A",
  "core-retention-check": "A",
  "vscode:check": "A",
  "import-pptx-check": "C",
  "import-pptx-package-check": "C",
  "import-pptx-convert-check": "C",
  "import-pptx-corpus-check": "C",
  "public-pairs-check": "C",
} as const;

export const checks: Record<string, "A" | "C"> = {
  ...Object.fromEntries(
    Object.entries(browserChecks)
      .filter(([name]) => name.endsWith("-check"))
      .map(([name, check]) => [name, check.place]),
  ),
  ...standaloneChecks,
};
