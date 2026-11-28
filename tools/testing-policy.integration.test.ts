import { globSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";
import { checks as browserChecks } from "../tests/playwright/registry.ts";
import { checks as registeredChecks, standaloneChecks } from "./testing-policy.ts";

const root = resolve(fileURLToPath(new URL(".", import.meta.url)), "..");
const read = (path: string) => readFileSync(resolve(root, path), "utf8");
const scripts = Object.keys((JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts);
const checks = scripts.filter(
  (name) => name.endsWith("-check") || name.endsWith("-perf") || name.startsWith("test:powerpoint") || name === "vscode:check",
);
const rows = Object.entries(registeredChecks).map(([name, place]) => ({ name, place }));
const ci = read(".github/workflows/ci.yml");
// Match executable workflow steps. Comments often mention deliberately manual checks.
const steps = [...ci.matchAll(/^ *-? *run: *(?:node tools\/guard-run\.ts )?pnpm ([\w:-]+)([^\n#]*)/gm)];
const inCi = new Set(steps.map(([, name]) => name!));
for (const [, name, args] of steps) {
  if (name !== "browser-check") continue;
  const selected = args?.trim().split(/\s+/)[0];
  if (selected) inCi.add(`browser-check ${selected}`);
  else for (const [key, check] of Object.entries(browserChecks)) if (check.place === "A") inCi.add(`browser-check ${key}`);
}

it("ブラウザ検証は登録を正本とし、テスト本体と対応する", () => {
  const commands = (JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts;
  const importsBrowserTest =
    /import\s*\{[^}]*\btest\b[^}]*\}\s*from\s*["'](?:[^"']*\/playwright\/fixtures\.ts|(?:@playwright|playwright)\/test)["']/;
  const cases = globSync(["tests/browser/**/*.ts", "tests/import-pptx/**/*.ts", "tests/visual/**/*.ts"], { cwd: root })
    .map((path) => path.replaceAll("\\", "/"))
    .filter((path) => importsBrowserTest.test(read(path)));
  expect(cases.sort()).toEqual(
    Object.values(browserChecks)
      .map((check) => check.file)
      .sort(),
  );
  for (const [name, check] of Object.entries(browserChecks)) {
    expect(read(check.file)).toContain(`test("${name}"`);
    expect(read(check.file)).not.toMatch(/chromium\.launch|startPlayground|server\.kill|process\.exit\(/);
  }
  // 個別の検証は pnpm browser-check <名前> で実行する。scriptsに名前ごとの入口を重ねて登録しない。
  for (const [name, command] of Object.entries(commands))
    if (command.startsWith("node tests/playwright/run.ts")) expect(name).toBe("browser-check");
});

it("検証のスクリプトはすべて登録され、ブラウザと単独実行で重複しない", () => {
  expect(rows.length).toBeGreaterThan(0);
  expect(Object.keys(standaloneChecks).filter((name) => name in browserChecks)).toEqual([]);
  expect(checks.filter((name) => !(name in standaloneChecks))).toEqual([]);
  expect(Object.keys(standaloneChecks).filter((name) => !scripts.includes(name))).toEqual([]);
});

it("置き場所Aの検証はCIで実行し、A以外はCIで実行しない", () => {
  expect(steps.some(([, name, args]) => name === "visual" && args?.trimStart().startsWith("self-test "))).toBe(true);
  expect(rows.filter((r) => r.place === "A" && !inCi.has(r.name)).map((r) => r.name)).toEqual([]);
  expect(rows.filter((r) => r.place !== "A" && inCi.has(r.name)).map((r) => r.name)).toEqual([]);
});

it("CIが実行するスクリプトはpackage.jsonにある", () => {
  // ブラウザ検証は browser-check がまとめて実行するので、名前ごとのscriptは持たない。
  const missing = steps.map(([, name]) => name!).filter((name) => !["install", "exec"].includes(name) && !scripts.includes(name));
  expect(missing).toEqual([]);
});
