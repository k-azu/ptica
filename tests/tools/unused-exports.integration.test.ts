import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, expect, it } from "vitest";
import { parseExports, parseModuleImports, unusedExports } from "../../tools/unused-exports.ts";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));

const workspaces: string[] = [];
afterEach(() => {
  for (const dir of workspaces.splice(0)) rmSync(dir, { recursive: true, force: true });
});
function workspace(files: Record<string, unknown>): string {
  const dir = mkdtempSync(join(tmpdir(), "unused-exports-"));
  workspaces.push(dir);
  for (const [file, content] of Object.entries(files)) {
    mkdirSync(dirname(join(dir, file)), { recursive: true });
    writeFileSync(join(dir, file), typeof content === "string" ? content : JSON.stringify(content));
  }
  return dir;
}

it("reads the names that export statements declare or forward and the names that imports take", () => {
  const exports = parseExports(
    [
      "export async function load() {}",
      "export const enum Kind { A }",
      "export abstract class Shape {}",
      "const local = 1;",
      "export { local as renamed, type Local };",
      'export { a as b, type C } from "./a.ts";',
      'export * from "./star.ts";',
      'export * as shapes from "./shapes.ts";',
      "  export const nested = 1;",
    ].join("\n"),
  );
  expect([...exports.own]).toEqual(["load", "Kind", "Shape", "renamed", "Local"]);
  expect([...exports.forwarded]).toEqual([
    ["b", { specifier: "./a.ts", name: "a" }],
    ["C", { specifier: "./a.ts", name: "C" }],
    ["shapes", { specifier: "./shapes.ts", name: "*" }],
  ]);
  expect(exports.stars).toEqual(["./star.ts"]);
  const imports = parseModuleImports(
    [
      'import { a, type B as C } from "./a.ts";',
      'import type { D } from "./d.ts";',
      'import E, * as all from "./e.ts";',
      "all.first();",
      "type Second = all.Second;",
      'import * as passed from "./passed.ts";',
      "use(passed);",
      'import type * as Types from "./types.ts";',
      "type Spread = typeof Types;",
      'import "./side-effect.ts";',
      'const { f, g: h } = await import("./f.ts");',
      "const lazy = await import('./lazy.ts');",
      "lazy.run();",
      'const value = (await import("./value.ts")).value;',
      'let typed: import("./typed.ts").Typed;',
      'await import("./effect.ts");',
      'const original = await importOriginal<typeof import("./mocked.ts")>();',
      // Code that a test bundles from a string imports too.
      "const bundle = 'import { f } from \"@ptica/core/engine\";';",
    ].join("\n"),
  );
  expect(imports).toEqual([
    { specifier: "./a.ts", names: ["a", "B"] },
    { specifier: "./d.ts", names: ["D"] },
    { specifier: "./e.ts", names: ["default", "first", "Second"] },
    // A namespace that the file passes on, spreads or takes the type of can lose any name.
    { specifier: "./passed.ts", names: "all" },
    { specifier: "./types.ts", names: "all" },
    { specifier: "@ptica/core/engine", names: ["f"] },
    { specifier: "./f.ts", names: ["f", "g"] },
    { specifier: "./lazy.ts", names: ["run"] },
    { specifier: "./value.ts", names: ["value"] },
    { specifier: "./typed.ts", names: ["Typed"] },
    { specifier: "./effect.ts", names: [] },
    { specifier: "./mocked.ts", names: "all" },
  ]);
});

it("reports the exports that only their own module uses, through entries, re-exports, namespaces and dynamic imports", () => {
  const src = ["..", "packages/core/src"].join("/");
  const dir = workspace({
    // The main entry is for applications and ./engine is internal, as in @ptica/core.
    "packages/core/package.json": { name: "@ptica/core", exports: { ".": "./src/basic.ts", "./engine": "./src/index.ts" } },
    "packages/core/src/basic.ts":
      'export { shown } from "./model.ts";\nexport * from "./shapes.ts";\nexport * as units from "./units.ts";\n',
    "packages/core/src/units.ts": "export const EMU_PER_POINT = 12700;\n",
    "packages/core/src/index.ts": 'export { dropped, kept, shown } from "./model.ts";\n',
    "packages/core/src/model.ts": [
      "export function shown() {}",
      "export function kept() {}",
      "export function dropped() {}",
      "export const local = 1;",
      "export type Seen = string;",
      "const value = local;",
      'const later = () => import("./lazy.ts");',
    ].join("\n"),
    "packages/core/src/shapes.ts": "export const square = 1;\nexport interface Square {}\n",
    "packages/core/src/lazy.ts": "export function later() {}\n",
    "packages/core/src/geometry.ts": "export const PI = 3;\nexport const TAU = 6;\n",
    "packages/core/src/model.unit.test.ts": 'import { kept } from "@ptica/core/engine";\n',
    // Built at run time, so that the rule that keeps tests on package entries does not read them as imports of this file.
    "tests/geometry.integration.test.ts": [
      `import * as geometry from "${src}/geometry.ts";`,
      `import type { Seen } from "${src}/model.ts";`,
      "const circle = 2 * geometry.PI;",
    ].join("\n"),
  });
  // The application entry uses model.ts's shown, but nothing imports it through the internal entry.
  expect(unusedExports(dir)).toEqual([
    "packages/core/src/geometry.ts: TAU",
    "packages/core/src/index.ts: dropped",
    "packages/core/src/index.ts: shown",
    "packages/core/src/model.ts: dropped",
    "packages/core/src/model.ts: local",
  ]);
});

it("leaves no unused export in package source files", () => {
  expect(unusedExports(root), "Drop the export keyword, or the declaration that nothing uses").toEqual([]);
});
