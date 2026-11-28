import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";
import { checks as browserChecks } from "./browser/registry.ts";
import { checks as registeredChecks, standaloneChecks } from "./testing-policy.ts";

const root = resolve(fileURLToPath(new URL(".", import.meta.url)), "..");
const read = (path: string) => readFileSync(resolve(root, path), "utf8");
const scripts = Object.keys((JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts);
const checks = scripts.filter((name) => name.endsWith("-check") || name === "vscode:check");
const rows = Object.entries(registeredChecks).map(([name, place]) => ({ name, place }));
const ci = read(".github/workflows/ci.yml");
const inCi = new Set([...ci.matchAll(/\bpnpm ([\w:-]+)/g)].map(([, name]) => name!));
if (inCi.has("browser-check")) for (const [name, check] of Object.entries(browserChecks)) if (check.place === "A") inCi.add(name);

it("ブラウザ検証は登録を正本とし、テスト本体と対応する", () => {
  const commands = (JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts;
  for (const [name, check] of Object.entries(browserChecks)) {
    expect(read(check.file)).toContain(`test("${name}"`);
    expect(read(check.file)).not.toMatch(/chromium\.launch|startPlayground|server\.kill|process\.exit\(/);
  }
  // 個別の検証は pnpm browser-check <名前> で実行する。scriptsに名前ごとの入口を重ねて登録しない。
  for (const [name, command] of Object.entries(commands))
    if (command.startsWith("node tools/browser/run.ts")) expect(name).toBe("browser-check");
});

it("検証のスクリプトはすべて登録され、ブラウザと単独実行で重複しない", () => {
  expect(rows.length).toBeGreaterThan(0);
  expect(Object.keys(standaloneChecks).filter((name) => name in browserChecks)).toEqual([]);
  expect(Object.keys(standaloneChecks).sort()).toEqual(checks.sort());
});

it("置き場所Aの検証はCIで実行し、A以外はCIで実行しない", () => {
  expect(rows.filter((r) => r.place === "A" && !inCi.has(r.name)).map((r) => r.name)).toEqual([]);
  expect(rows.filter((r) => r.place !== "A" && inCi.has(r.name)).map((r) => r.name)).toEqual([]);
});

it("CIが実行するスクリプトはpackage.jsonにある", () => {
  // ブラウザ検証は browser-check がまとめて実行するので、名前ごとのscriptは持たない。
  const missing = [...inCi].filter((name) => !["install", "exec"].includes(name) && !(name in browserChecks) && !scripts.includes(name));
  expect(missing).toEqual([]);
});
