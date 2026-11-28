import { defineConfig } from "playwright/test";
import { defaults, webServer } from "../config.ts";

const server = webServer("playground");
export default defineConfig({
  ...defaults,
  testMatch: "tools/browser/lifecycle/probe.spec.ts",
  outputDir: process.env.PTICA_LIFECYCLE_OUTPUT!,
  webServer: {
    ...server,
    command: "node tools/browser/lifecycle/server.ts",
    ...(process.env.PTICA_LIFECYCLE_MODE === "startup" ? { wait: { stdout: /起動しないサーバー/ }, timeout: 2_000 } : {}),
  },
});
