import { fileURLToPath } from "node:url";
import { test as base } from "playwright/test";
import type { Playground } from "../../apps/playground/src/playground.ts";
import type { ServerName } from "./registry.ts";

declare global {
  interface Window {
    /** プレイグラウンドが検証用に公開する操作の入口（apps/playground/src/main.ts）。 */
    playground: Playground;
  }
}

export const test = base;

/** PowerPointとの比較・画素の検証で使う計測用のフォント設定で、Chromiumを起動する。 */
export const measurementFonts = {
  env: { ...process.env, FONTCONFIG_FILE: fileURLToPath(new URL("../visual/fonts.conf", import.meta.url)) },
};

export function serverURL(name: ServerName): string {
  const port = process.env[`PTICA_${name.toUpperCase()}_PORT`];
  if (!port || !/^\d+$/.test(port)) throw new Error(`検証用サーバーが起動していません: ${name}`);
  return `http://localhost:${port}/${name === "preview" ? "" : "?zoom=actual"}`;
}

/** 既存の検証CLIの引数を、Playwright自身の引数と分けて渡す。 */
export function checkArgs(): string[] {
  return JSON.parse(process.env.PTICA_CHECK_ARGS ?? "[]") as string[];
}
