import { execFileSync } from "node:child_process";
import { expect, it } from "vitest";

// Parsing the definitions and formatting three tables with Biome take about two seconds alone, so give it room under
// concurrent load.
const GENERATION_TIMEOUT = 30_000;

it(
  "keeps the DrawingML preset tables as tools/gen-presets.ts generates them (run node tools/gen-presets.ts to regenerate)",
  () => {
    let output = "";
    try {
      execFileSync(process.execPath, ["tools/gen-presets.ts", "--check"], { encoding: "utf8", stdio: "pipe" });
    } catch (error) {
      output = String((error as { stderr?: string }).stderr ?? error);
    }
    expect(output).toBe("");
  },
  GENERATION_TIMEOUT,
);
