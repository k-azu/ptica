import { defineConfig } from "vitest/config";
import { testGroups } from "./tools/test-groups.ts";

const groups = testGroups(import.meta.dirname);
export default defineConfig({
  test: {
    // 論理コア数まで並列にすると、全体の時間はほぼ縮まず、個々のテストが遅くなって制限時間を超える。
    // 手元では物理コア数を目安に50%とし、CIはVitestの自動並列数を使う。
    ...(process.env.CI ? {} : { maxWorkers: "50%" }),
    projects: Object.entries(groups).map(([name, include]) => ({
      test: {
        name,
        include,
        // 状態隔離を維持し、全件比較で互換性と起動コストの改善を確認したworker threadを使う。
        pool: "threads",
        // コード生成はCPU負荷が高いため、独立したグループで単独実行する。
        sequence: { groupOrder: name === "integration-generation" ? 0 : 1 },
        ...(name === "integration-generation" ? { maxWorkers: 1 } : {}),
        ...(name === "integration-sdk" ? { globalSetup: ["tools/ooxml-validate/global-setup.ts"] } : {}),
      },
    })),
  },
});
