import { resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { ExtensionRegistry } from "@ptica/core";
import { CustomRendererRegistry } from "@ptica/extension-office/renderer";
import { describe, expect, it } from "vitest";
import { importEdges, reachableFiles, workspacePackages } from "../tools/dependency-policy.ts";

// Every extension that a host passes to createSlideSdk lays out its entry points the same way (see SlideExtension):
// the main entry exports the extension without renderers, ./renderer creates the renderers, and ./ui holds the parts of
// the standard UI and the canvas. Chart and SmartArt are parts of the Office extension, which hosts never assemble.
const OFFICE_PARTS = ["@ptica/extension-chart", "@ptica/extension-smartart"];

const root = process.cwd();
const packages = workspacePackages(root);
const edges = importEdges(root, packages);
const extensions = packages.filter((pkg) => /^@ptica\/(?:extension|example)-/.test(pkg.name) && !OFFICE_PARTS.includes(pkg.name));
const load = (file: string) => import(pathToFileURL(resolve(root, file)).href) as Promise<Record<string, unknown>>;

it("finds the extensions that hosts assemble", () => {
  expect(extensions.map((pkg) => pkg.name)).toEqual(
    expect.arrayContaining([
      "@ptica/extension-office",
      "@ptica/extension-vega-lite",
      "@ptica/extension-bar-chart",
      "@ptica/example-kpi",
      "@ptica/example-text-card",
    ]),
  );
});

describe.each(extensions.map((pkg) => [pkg.name, pkg] as const))("%s", (_, pkg) => {
  it("exports the extension without renderers from its main entry", async () => {
    const entry = await load(pkg.exports.get(".")!);
    const found = Object.entries(entry).filter(
      ([, value]) =>
        typeof value === "object" && value !== null && "id" in value && (value as { model?: unknown }).model instanceof ExtensionRegistry,
    );
    expect(found.map(([name]) => name)).toEqual([expect.stringMatching(/Extension$/)]);
    expect(found[0]![1]).not.toHaveProperty("renderers");
  });

  it("creates its renderers from ./renderer and keeps the main entry free of renderers and UI", async () => {
    expect([...pkg.exports.keys()].filter((path) => !path.endsWith(".json")).sort()).toEqual(expect.arrayContaining([".", "./renderer"]));
    expect([...pkg.exports.keys()]).not.toContain("./host");
    const renderer = await load(pkg.exports.get("./renderer")!);
    const create = Object.entries(renderer).filter(([name]) => /^create\w+Renderers$/.test(name));
    expect(create).toHaveLength(1);
    expect((create[0]![1] as () => unknown)()).toBeInstanceOf(CustomRendererRegistry);
    const reached = reachableFiles(pkg.exports.get(".")!, edges);
    for (const path of ["./renderer", "./ui"]) {
      const file = pkg.exports.get(path);
      if (file) expect(reached, `${pkg.name} ${path}`).not.toContain(file);
    }
  });
});
