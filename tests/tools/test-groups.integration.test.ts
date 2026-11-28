import { globSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { expect, it } from "vitest";
import { generationTests, sdkTests, testGroups, testKind } from "../../tools/test-groups.ts";
import { suites } from "../../tools/testing-policy.ts";

const root = resolve(import.meta.dirname, "../..");
it("発見した全試験を一度ずつ実行し、環境の定義と検証対象を整合させる", () => {
  const groups = testGroups(root);
  const all = Object.values(groups).flat();
  const discovered = globSync(["packages/*/src/**/*.test.ts", "apps/*/src/**/*.test.ts", "tools/**/*.test.ts", "tests/**/*.test.ts"], {
    cwd: root,
  });
  expect(all.toSorted()).toEqual(discovered.map((file) => file.replaceAll("\\", "/")).sort());
  expect(new Set(all).size).toBe(all.length);
  expect(groups["integration-sdk"].toSorted()).toEqual(sdkTests.toSorted());
  expect(groups["integration-generation"]).toEqual(generationTests);
  for (const [project, files] of Object.entries(groups))
    for (const file of files) expect(testKind(file), file).toBe(project === "unit" ? "unit" : "integration");
});
it("Stopは単体、push前とCIは結合を含む全件検証の入口を保つ", () => {
  const { scripts } = JSON.parse(readFileSync(resolve(root, "package.json"), "utf8"));
  expect(scripts.test).toBe("vitest run");
  expect(scripts["test:unit"]).toBe("vitest run --project unit --maxWorkers 50%");
  expect(scripts["test:integration"]).toBe(
    Object.keys(testGroups(root))
      .filter((name) => name !== "unit")
      .reduce((command, name) => `${command} --project ${name}`, "vitest run"),
  );
  expect(scripts.check).toBe("node tools/harness/check.ts full");
  expect(suites.sdk.checks.some((step) => step.args[0] === "check")).toBe(true);
});
