import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import type { PlaywrightTestConfig } from "playwright/test";
import type { ServerName } from "./registry.ts";

export const root = fileURLToPath(new URL("../../", import.meta.url));

export function webServer(name: ServerName): Exclude<NonNullable<PlaywrightTestConfig["webServer"]>, unknown[]> {
  const command =
    name === "preview"
      ? "node tools/import-pptx/preview-server.ts"
      : `node apps/playground/server.ts${name === "table" ? " packages/ooxml/examples/table-deck.ts" : name === "large" ? " apps/playground/decks/large.ts" : ""}`;
  return {
    command,
    cwd: root,
    env: { PORT: "0" },
    wait: { stdout: new RegExp(`http://localhost:(?<ptica_${name}_port>\\d+)/`) },
    timeout: 20_000,
    // 検証用サーバーの永続化は不要。標準の終了処理でesbuildを含むプロセスグループを停止する。
    reuseExistingServer: false,
  };
}

export const defaults: PlaywrightTestConfig = {
  testDir: resolve(root, "tools"),
  outputDir: resolve(root, "out/browser-results"),
  workers: 1,
  fullyParallel: false,
  retries: 0,
  forbidOnly: !!process.env.CI,
  maxFailures: 0,
  timeout: 150_000,
  reporter: "list",
  use: { browserName: "chromium", headless: true, actionTimeout: 10_000, navigationTimeout: 30_000 },
};
