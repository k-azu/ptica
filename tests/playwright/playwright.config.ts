import { defineConfig } from "playwright/test";
import { defaults, webServer } from "./config.ts";
import { checks, type ServerName } from "./registry.ts";

const selected = process.env.PTICA_BROWSER_CASE;
if (selected && !checks[selected]) throw new Error(`不明なブラウザ検証です: ${selected}`);
const entries = selected
  ? [checks[selected]!]
  : Object.values(checks).filter((check) => check.place === "A" && (process.env.PTICA_BROWSER_PHASE !== "functional" || !check.isolated));
const servers = [...new Set(entries.flatMap((check) => check.servers))] as ServerName[];

export default defineConfig({
  ...defaults,
  workers: entries.every((check) => check.place === "A" && !check.isolated) ? 2 : 1,
  testMatch: entries.map((check) => check.file),
  webServer: servers.map(webServer),
});
