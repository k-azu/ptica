import { readFileSync } from "node:fs";
import { dirname, relative, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { ExtensionRegistry } from "@ptica/core/app-api";
import { CustomRendererRegistry } from "@ptica/renderer";
import { describe, expect, it } from "vitest";
import { type WorkspacePackage, workspacePackages } from "../tools/dependency-policy.ts";

// Every extension package lays out its entry points the same way (see SlideExtension): the main entry exports the
// extension without renderers, ./renderer exports it with the renderers of the custom elements that it adds, and ./ui
// exports it with the parts of the standard UI and the canvas.

const root = process.cwd();
const packages = workspacePackages(root);
const extensions = packages.filter((pkg) => /^@ptica\/(?:extension|example)-/.test(pkg.name));
const load = (file: string) => import(pathToFileURL(resolve(root, file)).href) as Promise<Record<string, unknown>>;
// Vitest runs vega-lite outside its module graph, and vega-lite imports vega, so the Vega-Lite renderers load a second
// copy of @ptica/vega-runtime and, through it, of @ptica/core. It takes over a second in a full run, so give it room
// under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

// The entries of rendering and of the UI, which the main entry of an extension must not reach.
const viewEntries = new Set([
  ...extensions.flatMap((pkg) => ["./renderer", "./ui", "./canvas"].flatMap((path) => pkg.exports.get(path) ?? [])),
]);
const viewPackages = ["@ptica/renderer", "@ptica/canvas", "@ptica/editor-ui", "@ptica/text-editor"];

// Imports that load code at run time: type-only imports and exports are left out.
const VALUE_IMPORT = /(?:^|[^\w.$])(?:import|export)\s+(?!type[\s{])(?:[\w*${}\s,]+?\s+from\s+)?["']([^"']+)["']/g;
function packageOf(specifier: string): WorkspacePackage | undefined {
  return packages
    .filter((pkg) => specifier === pkg.name || specifier.startsWith(`${pkg.name}/`))
    .sort((a, b) => b.name.length - a.name.length)[0];
}
/** The files that an entry loads, following relative imports and the entries of workspace packages. */
function loadedFiles(entry: string): { files: Set<string>; packages: Set<string> } {
  const files = new Set<string>();
  const reached = new Set<string>();
  const stack = [entry];
  while (stack.length) {
    const file = stack.pop()!;
    if (files.has(file)) continue;
    files.add(file);
    for (const [, specifier] of readFileSync(resolve(root, file), "utf8").matchAll(VALUE_IMPORT)) {
      if (specifier!.startsWith(".")) stack.push(relative(root, resolve(root, dirname(file), specifier!)).replaceAll("\\", "/"));
      const pkg = packageOf(specifier!);
      if (!pkg) continue;
      reached.add(specifier!);
      const target = pkg.exports.get(`.${specifier!.slice(pkg.name.length)}`);
      if (target?.endsWith(".ts")) stack.push(target);
    }
  }
  return { files, packages: reached };
}

it("finds the extensions that hosts assemble", () => {
  expect(extensions.map((pkg) => pkg.name)).toEqual(
    expect.arrayContaining([
      "@ptica/extension-office",
      "@ptica/extension-chart",
      "@ptica/extension-smartart",
      "@ptica/extension-vega-lite",
      "@ptica/extension-bar-chart",
      "@ptica/example-kpi",
      "@ptica/example-text-card",
    ]),
  );
});

describe.each(extensions.map((pkg) => [pkg.name, pkg] as const))("%s", (_, pkg) => {
  it(
    "exports the extension without renderers from its main entry, and with its renderers from ./renderer",
    {
      timeout: HEAVY_TEST_TIMEOUT,
    },
    async () => {
      expect([...pkg.exports.keys()]).not.toContain("./host");
      const entry = await load(pkg.exports.get(".")!);
      const found = Object.entries(entry).filter(
        ([, value]) =>
          typeof value === "object" && value !== null && "id" in value && (value as { model?: unknown }).model instanceof ExtensionRegistry,
      );
      expect(found.map(([name]) => name)).toEqual([expect.stringMatching(/Extension$/)]);
      const extension = found[0]![1] as { id: string; model: ExtensionRegistry };
      expect(extension).not.toHaveProperty("renderers");

      // ./renderer exports one bundle: the extension of the main entry with a renderer of the same version for each
      // custom element that the model adds.
      const elements = extension.model.capabilities().filter(({ id }) => extension.model.definition(id));
      const rendererFile = pkg.exports.get("./renderer");
      if (!elements.length && !rendererFile) return;
      expect(rendererFile, "./renderer").toBeDefined();
      const bundles = Object.entries(await load(rendererFile!)).filter(
        ([, value]) =>
          typeof value === "object" && value !== null && (value as { renderers?: unknown }).renderers instanceof CustomRendererRegistry,
      );
      expect(bundles.map(([name]) => name)).toEqual([expect.stringMatching(/RenderExtension$/)]);
      const bundle = bundles[0]![1] as { id: string; model: ExtensionRegistry; renderers: CustomRendererRegistry };
      expect(bundle.id).toBe(extension.id);
      expect(bundle.model).toBe(extension.model);
      for (const { id, version } of elements) expect(bundle.renderers.get(id)?.version, id).toBe(version);
    },
  );

  it("keeps the code of rendering and of the UI out of its main entry", () => {
    const { files, packages: reached } = loadedFiles(pkg.exports.get(".")!);
    expect([...files].filter((file) => viewEntries.has(file))).toEqual([]);
    expect([...reached].filter((specifier) => viewPackages.some((name) => specifier === name || specifier.startsWith(`${name}/`)))).toEqual(
      [],
    );
  });
});
