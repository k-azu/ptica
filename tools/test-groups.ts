// Discover unit and integration test files and assign them to Vitest projects.
// vitest.config.ts calls testGroups() when a test run starts.

import { globSync } from "node:fs";

export type TestKind = "unit" | "integration";

// 検証対象の分類と、実行に必要な環境・スケジューリングは別々に管理する。
// DOMは各ファイルの @vitest-environment または明示的なWindow生成で選ぶ。
export const sdkTests = [
  "packages/ooxml/src/openxml-sdk.integration.test.ts",
  "packages/example-kpi/src/workflow.integration.test.ts",
  "packages/example-text-card/src/headless.integration.test.ts",
];
export const generationTests = [
  "tests/import-pptx/fixture-generation.integration.test.ts",
  "tests/tools/schema-checks.integration.test.ts",
];

export function testKind(name: string): TestKind {
  const match = /\.(unit|integration)\.test\.ts$/.exec(name);
  if (!match) throw new Error(`Name each test file by what it verifies (*.unit.test.ts / *.integration.test.ts): ${name}`);
  return match[1] as TestKind;
}

export function testGroup(name: string): "unit" | "integration" | "integration-sdk" | "integration-generation" {
  const kind = testKind(name);
  if (sdkTests.includes(name)) return "integration-sdk";
  if (generationTests.includes(name)) return "integration-generation";
  return kind;
}

export function testGroups(root: string) {
  const groups = {
    unit: [] as string[],
    integration: [] as string[],
    "integration-sdk": [] as string[],
    "integration-generation": [] as string[],
  };
  const files = globSync(["packages/*/src/**/*.test.ts", "apps/*/src/**/*.test.ts", "tools/**/*.test.ts", "tests/**/*.test.ts"], {
    cwd: root,
  })
    .map((file) => file.replaceAll("\\", "/"))
    .sort();
  for (const name of files) groups[testGroup(name)].push(name);
  for (const name of [...sdkTests, ...generationTests]) {
    if (!files.includes(name) || testKind(name) !== "integration") throw new Error(`Check the integration test registration: ${name}`);
  }
  return groups;
}
