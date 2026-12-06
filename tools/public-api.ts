// Record package entry points, exports and selected public class members for API review.
// Run `pnpm gen-public-api` after an intended API change and review tools/public-api.json.

import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";

const PACKAGES = [
  "core",
  "sdk",
  "drawingml",
  "document",
  "ooxml",
  "renderer",
  "llm-tools",
  "host-tools",
  "interaction",
  "text-editor",
  "canvas",
  "editor-ui",
  "extension-smartart",
  "extension-office",
  "extension-chart",
  "extension-bar-chart",
  "extension-vega-lite",
];
/**
 * Who each subpath entry point is for. tools/public-api.json records the names of every entry.
 * - app: authors of applications that embed the SDK, the canvas or the standard UI (creating, editing, rendering,
 *   importing and exporting documents). Compatibility is promised.
 * - extension: authors of extensions (the extension points of the model, rendering and PPTX, and the Office parts
 *   that extensions reuse). Compatibility is promised.
 * - internal: the packages released together with the entry. Applications, examples and example packages must not
 *   import it, and its names may change in any release.
 * When package.json exports gain a subpath, choose its audience here (a test fails until you do).
 * Do not put code that no other package needs into exports.
 */
export type Audience = "app" | "extension" | "internal";
export const SUBPATH_AUDIENCE: Record<string, Audience> = {
  "@ptica/core/app-api": "extension",
  "@ptica/core/basic": "app",
  "@ptica/core/drawing": "extension",
  "@ptica/core/engine": "internal",
  "@ptica/core/operations": "extension",
  "@ptica/core/schema": "extension",
  "@ptica/core/validation": "extension",
  "@ptica/drawingml/chart": "extension",
  "@ptica/drawingml/diagram": "extension",
  "@ptica/drawingml/geometry": "extension",
  "@ptica/drawingml/geometry-schema": "extension",
  "@ptica/drawingml/paint": "extension",
  "@ptica/ooxml/adapter": "extension",
  "@ptica/ooxml/basic": "app",
  "@ptica/ooxml/chart": "extension",
  "@ptica/renderer/adapter": "extension",
  "@ptica/renderer/basic": "app",
  "@ptica/editor-ui/office": "app",
  "@ptica/extension-office/canvas": "app",
  "@ptica/extension-office/document": "app",
  "@ptica/extension-office/model": "app",
  "@ptica/extension-office/pptx": "app",
  "@ptica/extension-office/renderer": "app",
  "@ptica/extension-chart/pptx": "app",
  "@ptica/extension-chart/renderer": "app",
  "@ptica/extension-smartart/pptx": "app",
  "@ptica/extension-bar-chart/host": "app",
  "@ptica/extension-bar-chart/renderer": "app",
  "@ptica/extension-bar-chart/ui": "app",
  "@ptica/extension-vega-lite/host": "app",
  "@ptica/extension-vega-lite/renderer": "app",
  "@ptica/extension-vega-lite/ui": "app",
};

/** package.json の exports のうち、コードのサブパス（"." と、CSS・JSON Schema以外）と、その入口のファイル。 */
export function subpathEntries(): [string, string][] {
  return PACKAGES.flatMap((name) => {
    const dir = `packages/${name}`;
    const exports = JSON.parse(readFileSync(`${dir}/package.json`, "utf8")).exports as Record<string, unknown>;
    return Object.entries(exports)
      .filter(([path, file]) => path !== "." && typeof file === "string" && file.endsWith(".ts"))
      .map(([path, file]): [string, string] => [`@ptica/${name}/${path.slice(2)}`, join(dir, file as string)]);
  });
}

const CLASSES = {
  SlideCanvas: "packages/canvas/src/slide-canvas.ts",
  StandardEditor: "packages/editor-ui/src/standard-editor.ts",
};
const RESERVED = new Set(["constructor", "if", "for", "while", "switch", "return", "catch"]);

function exportsOf(file: string, seen = new Set<string>()): string[] {
  if (seen.has(file)) return [];
  seen.add(file);
  const source = readFileSync(file, "utf8");
  const names = [
    ...source.matchAll(/^export (?:declare )?(?:async )?(?:abstract )?(?:function\s*\*?|const|class|interface|type|enum)\s+(\w+)/gm),
  ].map((match) => match[1]!);
  for (const [, list] of source.matchAll(/^export (?:type )?\{([^}]*)\}/gm))
    for (const item of list!.split(",")) {
      const name = item
        .trim()
        .replace(/^type /, "")
        .split(/ as /)
        .at(-1)!
        .trim();
      if (name) names.push(name);
    }
  for (const [, path] of source.matchAll(/^export \* from "([^"]+)"/gm)) {
    if (path!.startsWith(".")) names.push(...exportsOf(join(dirname(file), path!), seen));
    else if (path!.startsWith("@ptica/")) {
      const [, name, ...subpath] = path!.split("/"),
        dir = join("packages", name!);
      const entry = JSON.parse(readFileSync(join(dir, "package.json"), "utf8")).exports[subpath.length ? "./" + subpath.join("/") : "."];
      if (typeof entry === "string") names.push(...exportsOf(join(dir, entry), seen));
    }
  }
  return names;
}

function membersOf(file: string, name: string): string[] {
  const source = readFileSync(file, "utf8");
  const body = source.slice(source.indexOf(`export class ${name}`));
  return [...body.matchAll(/^ {2}(?:async |get |set |readonly )*([a-zA-Z]\w*)\s*[(<:=]/gm)]
    .map((match) => match[1]!)
    .filter((member) => !RESERVED.has(member));
}

const unique = (names: string[]) => [...new Set(names)].sort();

export function publicApi(): Record<string, string[]> {
  const api: Record<string, string[]> = {};
  for (const name of PACKAGES) {
    const dir = `packages/${name}`;
    const entry = JSON.parse(readFileSync(`${dir}/package.json`, "utf8")).exports["."];
    api[`@ptica/${name}`] = unique(exportsOf(join(dir, typeof entry === "string" ? entry : "./src/index.ts")));
  }
  for (const [path, file] of subpathEntries()) api[path] = unique(exportsOf(file));
  for (const [name, file] of Object.entries(CLASSES)) api[name] = unique(membersOf(file, name));
  return api;
}

if (process.argv[1]?.endsWith("public-api.ts")) {
  writeFileSync("tools/public-api.json", `${JSON.stringify(publicApi(), null, 2)}\n`);
  execFileSync("pnpm", ["exec", "biome", "format", "--write", "tools/public-api.json"]);
  console.log("wrote tools/public-api.json");
}
