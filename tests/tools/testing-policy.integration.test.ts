import { globSync, readFileSync } from "node:fs";
import { resolve } from "node:path";
import { expect, it } from "vitest";
import { ciSuites, pinnedInputSuites, runChecks, suites } from "../../tools/testing-policy.ts";
import { checks as browserChecks } from "../playwright/registry.ts";

const root = resolve(import.meta.dirname, "../..");
const read = (path: string) => readFileSync(resolve(root, path), "utf8");
const scripts = Object.keys((JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts);
const ci = read(".github/workflows/ci.yml");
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

it("runs the suites on pinned inputs in CI for every pull request, fetching only those that download", () => {
  const workflow = read(".github/workflows/pinned-inputs.yml");
  expect(workflow).toMatch(/^on:\n {2}pull_request:\n {2}push:\n {4}branches: \[main\]\n/m);
  // biome-ignore lint/suspicious/noTemplateCurlyInString: a GitHub Actions expression in the workflow.
  expect(workflow).toContain("run: pnpm verify ${{ matrix.suite }} ${{ matrix.fetch && '--fetch' || '' }}");
  const entries = [...workflow.matchAll(/- suite: (\S+)(?:\n\s+fetch: (\S+))?/g)].map(([, suite, fetch]) => ({ suite, fetch }));
  expect(entries.map((e) => e.suite).sort()).toEqual([...pinnedInputSuites].sort());
  // pnpm verify accepts --fetch only for these suites, and each caches the directory that its check downloads into.
  expect(entries.filter((e) => e.fetch).map((e) => e.suite)).toEqual(["imports", "corpus"]);
  expect(entries.find((e) => e.suite === "imports")!.fetch).toBe("out/import-pptx/external");
  expect(entries.find((e) => e.suite === "corpus")!.fetch).toBe("out/import-pptx/corpus");
});

it("runs exactly the portable suites in CI using the local entry point", () => {
  // biome-ignore lint/suspicious/noTemplateCurlyInString: a GitHub Actions expression in the workflow.
  expect(ci).toContain("run: pnpm verify ${{ matrix.suite }}");
  expect(
    ci
      .match(/suite: \[([^\]]+)\]/)?.[1]
      ?.split(",")
      .map((id) => id.trim())
      .sort(),
  ).toEqual([...ciSuites].sort());
  for (const suite of Object.values(suites)) {
    for (const check of suite.checks) expect(scripts).toContain(check.args[0]);
  }
  const scheduled = new Set<string>();
  for (const suite of Object.values(suites)) {
    for (const step of suite.checks) {
      scheduled.add(step.args[0]!);
      if ("pptx" in step) scheduled.add("validate-pptx");
    }
  }
  const entryPoints = scripts.filter(
    (name) =>
      name.endsWith("-check") ||
      name.endsWith("-perf") ||
      ["validate-pptx", "vscode:check", "vscode:package", "test:powerpoint"].includes(name),
  );
  expect(entryPoints.filter((name) => !scheduled.has(name))).toEqual([]);
  expect(suites.canvas.checks.filter((check) => check.args[0] === "browser-check")).toHaveLength(1);
  expect(browserChecks["editing-layout-check"]!.place).toBe("C");
});

it("keeps live model trials opt-in and checks their scripted references in CI", () => {
  const ciCommands = Object.values(suites)
    .filter((suite) => suite.environment === "CI")
    .flatMap((suite) => suite.checks.map((check) => check.args));
  expect(ciCommands.filter((args) => args[0] === "mcp-eval")).toEqual([
    ["mcp-eval", "--reference"],
    ["mcp-eval", "--reference", "--language", "ja"],
  ]);
  expect(suites["mcp-usability"].checks.map((check) => check.args)).toEqual([["mcp-eval", "--repeat", "3"]]);
});

it("checks both schema versions on current exports even when a browser case fails", () => {
  const step = suites.canvas.checks[0]!;
  const calls: string[][] = [];
  let n = 0;
  const snapshot = () =>
    new Map([
      ["out/old.pptx", "old"],
      ["out/current.pptx", String(n++)],
    ]);
  expect(
    runChecks(
      [step],
      false,
      (args) => {
        calls.push(args);
        return args[0] !== "browser-check";
      },
      snapshot,
    ),
  ).toBe(false);
  expect(calls).toEqual([
    ["browser-check"],
    ["validate-pptx", "--version", "Office2007", "out/current.pptx"],
    ["validate-pptx", "--version", "Office2010", "out/current.pptx"],
  ]);
  expect(
    runChecks(
      [step],
      false,
      () => true,
      () => new Map([["out/old.pptx", "old"]]),
    ),
  ).toBe(false);
});
