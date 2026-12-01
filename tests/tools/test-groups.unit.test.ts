import { expect, it } from "vitest";
import { testGroup, testKind } from "../../tools/test-groups.ts";

it("パッケージ名によらずファイル名で検証対象を分類する", () => {
  expect(testKind("packages/core/src/editor.integration.test.ts")).toBe("integration");
  expect(testKind("packages/editor-ui/src/shape-gallery.unit.test.ts")).toBe("unit");
  expect(testKind("apps/vscode/src/auto-save.unit.test.ts")).toBe("unit");
});
it("未分類・綴り違いを黙って結合テストへ含めない", () => {
  for (const name of ["editor.test.ts", "editor.units.test.ts", "editor.integration.test.ts.bak"])
    expect(() => testKind(name)).toThrow("Name each test file");
});
it("単体DOM部品と結合の実行環境を検証対象と区別する", () => {
  expect(testGroup("packages/editor-ui/src/shape-gallery.unit.test.ts")).toBe("unit");
  expect(testGroup("tests/playwright/lifecycle.integration.test.ts")).toBe("integration");
  expect(testGroup("packages/ooxml/src/openxml-sdk.integration.test.ts")).toBe("integration-sdk");
  expect(testGroup("tests/tools/schema-checks.integration.test.ts")).toBe("integration-generation");
});
