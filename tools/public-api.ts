// Record package entry points, exports and selected public class members for API review.
// Run `pnpm gen-public-api` after an intended API change and review tools/public-api.json.

import { execFileSync } from "node:child_process";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, posix } from "node:path";
import { importSpecifiers } from "./dependency-policy.ts";

const PACKAGES = [
  "zip",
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
  "@ptica/extension-bar-chart/renderer": "app",
  "@ptica/extension-bar-chart/ui": "app",
  "@ptica/extension-vega-lite/renderer": "app",
  "@ptica/extension-vega-lite/ui": "app",
};

/**
 * Who a package's main entry is for, when it is not for applications. The audiences mean the same as above.
 * @ptica/zip holds the ZIP checks that @ptica/document and @ptica/ooxml share.
 */
export const MAIN_ENTRY_AUDIENCE: Record<string, Audience> = {
  "@ptica/zip": "internal",
};

/** The internal entry points: subpaths and main entries. */
export function internalEntries(): string[] {
  return Object.entries({ ...SUBPATH_AUDIENCE, ...MAIN_ENTRY_AUDIENCE }).flatMap(([path, audience]) =>
    audience === "internal" ? [path] : [],
  );
}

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

/**
 * The dist declaration files of app and extension entries that still import @ptica/core/engine, by package. Most of the
 * names they import are exported under the same name by @ptica/core/app-api, but switching them waits for a decision
 * (PaintEdit, SnapGuide, TableBorderTarget and TextFormat are on no public entry). Remove a file once its declarations
 * import only public entries. The test fails on a new file and on a file that no longer needs its exception.
 */
export const INTERNAL_DECLARATION_EXCEPTIONS: Record<string, string[]> = {
  canvas: [
    "canvas-find",
    "canvas-internals",
    "clipboard",
    "document-codec",
    "document-editor",
    "fonts",
    "image-file",
    "plugins",
    "slide-canvas",
  ],
  "editor-ui": ["color-picker", "standard-editor"],
  "extension-chart": ["chart"],
  "extension-office": ["index", "model"],
  "extension-smartart": ["binding", "smartart", "smartart-layout"],
  interaction: ["drag", "handles", "selection", "shape-adjustments"],
  "llm-tools": ["definitions", "design-content", "fit-text", "layout", "proposal-session", "read-view", "tools", "update-layout"],
  ooxml: [
    "basic",
    "basic-drawing",
    "export",
    "exporters",
    "graphic-frames",
    "import/chart",
    "import/convert",
    "import/diagnostics",
    "import/element-readers",
    "import/graphic-frames",
    "import/styles",
    "slide",
    "templates",
  ],
  renderer: [
    "custom",
    "custom-static",
    "export",
    "gradient-fill",
    "pdf",
    "print",
    "render",
    "style",
    "table-measure",
    "text-layout",
    "text-measure",
  ],
  "text-editor": ["clipboard-html", "text-editing"],
};

/**
 * Where the declarations of app and extension entries import an internal entry, as "file: specifier" lines. It reads the
 * declaration files that `tsc -b` writes to each package's dist directory, which is what an installed package exposes, and
 * follows their relative imports. Each package's own entries are checked separately, so imports of other packages' public
 * entries are not followed.
 */
export function internalDeclarationReferences(): string[] {
  const internal = new Set(internalEntries());
  const found = new Set<string>();
  const seen = new Set<string>();
  const visit = (file: string): void => {
    if (seen.has(file)) return;
    seen.add(file);
    if (!existsSync(file)) throw new Error(`Missing declaration file ${file}. Run pnpm build.`);
    for (const specifier of importSpecifiers(readFileSync(file, "utf8"))) {
      // Declarations keep the extension of the source import (.ts or .js) for a relative path.
      if (specifier.startsWith(".")) visit(posix.join(posix.dirname(file), specifier.replace(/(?<!\.d)\.(?:ts|js)$/, ".d.ts")));
      else if (internal.has(specifier)) found.add(`${file}: ${specifier}`);
    }
  };
  for (const name of PACKAGES) {
    const dir = `packages/${name}`;
    const manifest = JSON.parse(readFileSync(`${dir}/package.json`, "utf8"));
    for (const [path, target] of Object.entries(manifest.publishConfig?.exports ?? {})) {
      const types = (target as { types?: string }).types;
      if (!types || internal.has(`@ptica/${name}${path.slice(1)}`)) continue;
      visit(posix.join(dir, types));
    }
  }
  return [...found].sort();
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
