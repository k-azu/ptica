import { type SpawnSyncOptions, type SpawnSyncReturns, spawnSync } from "node:child_process";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { root } from "./config.ts";
import { checks } from "./registry.ts";

type Runner = (command: string, args: string[], options: SpawnSyncOptions) => Pick<SpawnSyncReturns<Buffer>, "status" | "error">;

export function runBrowserCheck(name?: string, args: string[] = [], run: Runner = spawnSync): number {
  if (name && !checks[name]) throw new Error(`不明なブラウザ検証です: ${name}。tests/playwright/registry.ts にある名前を指定してください`);
  const cli = fileURLToPath(new URL("cli.js", import.meta.resolve("playwright/package.json")));
  // 通常の検証のブラウザ・サーバーが終了してから、測定ごとに新しいプロセスを使う。
  // 同じrunner内の直列化だけにせず、先行する検証のリソースも測定から分離する。
  const runs = name
    ? [name]
    : [
        undefined,
        ...Object.entries(checks)
          .filter(([, check]) => check.place === "A" && check.isolated)
          .map(([key]) => key),
      ];
  let failed = false;
  for (const selected of runs) {
    // Playwright clears its output directory at startup. Keep concurrent reference comparisons independent.
    const output = resolve(root, "out/browser-results", `${process.pid}-${selected ?? "functional"}`);
    const result = run(process.execPath, [cli, "test", "--config", "tests/playwright/playwright.config.ts", "--output", output], {
      cwd: root,
      stdio: "inherit",
      env: {
        ...process.env,
        PTICA_BROWSER_CASE: selected ?? "",
        PTICA_BROWSER_PHASE: selected ? "" : "functional",
        PTICA_CHECK_ARGS: JSON.stringify(args),
      },
    });
    if (result.error) throw result.error;
    if (result.status !== 0) failed = true;
  }
  return failed ? 1 : 0;
}
