import { configDefaults, defineConfig } from "vitest/config";
import { testGroups } from "./tools/test-groups.ts";

const groups = testGroups(import.meta.dirname);
export default defineConfig({
  test: {
    // Running one worker per logical core barely shortens the run and slows individual tests past their timeouts.
    // Locally, use 50% as an approximation of the physical cores. CI uses Vitest's automatic worker count.
    ...(process.env.CI ? {} : { maxWorkers: "50%" }),
    // Also list tests that use more than a fifth of their timeout. The list never fails the run. Keep Vitest's defaults,
    // which depend on the environment (compact output for agents, annotations in GitHub Actions).
    reporters: [...configDefaults.reporters, "./tools/slow-test-reporter.ts"],
    projects: Object.entries(groups).map(([name, include]) => ({
      test: {
        name,
        include,
        // Worker threads keep test isolation; a full-suite comparison confirmed compatibility and lower startup cost.
        pool: "threads",
        // Code generation is CPU-intensive, so it runs alone in its own group.
        sequence: { groupOrder: name === "integration-generation" ? 0 : 1 },
        ...(name === "integration-generation" ? { maxWorkers: 1 } : {}),
        ...(name === "integration-sdk" ? { globalSetup: ["tools/ooxml-validate/global-setup.ts"] } : {}),
      },
    })),
  },
});
