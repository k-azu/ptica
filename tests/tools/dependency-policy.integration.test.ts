import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import {
  dependencyViolations,
  type FileRole,
  type ImportEdge,
  importEdges,
  internalEntryImports,
  parseImports,
  rootViolations,
  testSourceImports,
  type WorkspacePackage,
  workspacePackages,
} from "../../tools/dependency-policy.ts";
import { internalEntries } from "../../tools/public-api.ts";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));

/** A package whose runtime lists dependencies and peerDependencies alike; peers and optional name the peers among them. */
function pkg(
  name: string,
  options: Partial<Record<"runtime" | "peers" | "optional" | "dev" | "references", string[]>> = {},
  exports: Record<string, string> = {},
) {
  const dir = `packages/${name.replace("@ptica/", "")}`;
  const peers = [...(options.peers ?? []), ...(options.optional ?? [])];
  return {
    dir,
    name,
    runtime: new Set(options.runtime ?? []),
    dependencies: new Set((options.runtime ?? []).filter((dependency) => !peers.includes(dependency))),
    optional: new Set(options.optional ?? []),
    dev: new Set(options.dev ?? []),
    aliases: new Map<string, string>(),
    project: true,
    references: new Set(options.references ?? options.runtime ?? []),
    exports: new Map(Object.entries(exports).map(([path, file]) => [path, `${dir}/${file}`])),
  } satisfies WorkspacePackage;
}
const edge = (file: string, target: string, role: FileRole = "source", typeOnly = false): ImportEdge => ({
  file,
  role,
  specifier: target,
  typeOnly,
  target,
});
const base = [pkg("@ptica/drawingml"), pkg("@ptica/core", { runtime: ["@ptica/drawingml"] })];

// A workspace written to a temporary directory, for the checks that read package.json, tsconfig.json and source files.
const workspaces: string[] = [];
afterEach(() => {
  for (const dir of workspaces.splice(0)) rmSync(dir, { recursive: true, force: true });
});
function workspace(files: Record<string, unknown>): string {
  const dir = mkdtempSync(join(tmpdir(), "dependency-policy-"));
  workspaces.push(dir);
  for (const [file, content] of Object.entries(files)) {
    mkdirSync(dirname(join(dir, file)), { recursive: true });
    writeFileSync(join(dir, file), typeof content === "string" ? content : JSON.stringify(content));
  }
  return dir;
}
const manifest = (name: string, dependencies: Record<string, string> = {}) => ({ name, dependencies });
const violationsIn = (dir: string) => {
  const packages = workspacePackages(dir);
  return dependencyViolations(packages, importEdges(dir, packages));
};

describe("依存の方針の検出", () => {
  it("reports nothing for a workspace that follows the rules", () => {
    const packages = [
      ...base,
      pkg("@ptica/editor-ui", { runtime: ["@ptica/core"], dev: ["@ptica/extension-a"] }),
      pkg(
        "@ptica/extension-a",
        { runtime: ["@ptica/core", "@ptica/editor-ui"], peers: ["@ptica/core"], optional: ["@ptica/editor-ui"], dev: ["@ptica/core"] },
        { ".": "src/index.ts", "./ui": "src/ui.ts" },
      ),
      pkg("@ptica/extension-b", { runtime: ["@ptica/extension-a"] }),
      { ...pkg("@ptica/playground", { runtime: ["@ptica/extension-b"], references: [] }), dir: "apps/playground" },
    ];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/extension-a/src/index.ts", "@ptica/core"),
      edge("packages/extension-a/src/ui.ts", "@ptica/editor-ui"),
      edge("packages/extension-b/src/index.ts", "@ptica/extension-a"),
      edge("packages/editor-ui/src/index.ts", "@ptica/core"),
      edge("packages/editor-ui/src/index.unit.test.ts", "@ptica/extension-a", "test"),
      edge("apps/playground/src/main.ts", "@ptica/extension-b"),
    ];
    expect(dependencyViolations(packages, edges)).toEqual([]);
  });

  it("core・drawingmlへ上の層の依存を足すと失敗する", () => {
    const packages = [
      pkg("@ptica/drawingml", { runtime: ["@ptica/core"] }),
      pkg("@ptica/core", { runtime: ["@ptica/drawingml", "@ptica/renderer"] }),
      pkg("@ptica/renderer"),
    ];
    const found = dependencyViolations(packages, []);
    expect(found.some((f) => f.startsWith("@ptica/drawingml: may depend only on"))).toBe(true);
    expect(found.some((f) => f.startsWith("@ptica/core: may depend only on"))).toBe(true);
    expect(found.some((f) => f.startsWith("Dependency cycle"))).toBe(true);
  });

  it("apps と editor-ui 以外が editor-ui に必須の依存を持つと失敗する", () => {
    const packages = [...base, pkg("@ptica/editor-ui"), pkg("@ptica/extension-a", { runtime: ["@ptica/editor-ui"] })];
    expect(dependencyViolations(packages, [])).toContain(
      "@ptica/extension-a: @ptica/editor-ui is a reference implementation. Outside apps, make it an optional peerDependency.",
    );
  });

  it("省略可能にした editor-ui へ ui 以外の入口から届くと失敗する", () => {
    const packages = [
      ...base,
      pkg("@ptica/editor-ui"),
      pkg(
        "@ptica/extension-a",
        { runtime: ["@ptica/editor-ui"], optional: ["@ptica/editor-ui"] },
        { ".": "src/index.ts", "./ui": "src/ui.ts" },
      ),
    ];
    const edges = [
      {
        file: "packages/extension-a/src/index.ts",
        role: "source" as const,
        specifier: "./fields.ts",
        typeOnly: false,
        resolved: "packages/extension-a/src/fields.ts",
      },
      edge("packages/extension-a/src/fields.ts", "@ptica/editor-ui"),
    ];
    expect(dependencyViolations(packages, edges)).toContain(
      "@ptica/extension-a: the entry point . imports @ptica/editor-ui through packages/extension-a/src/fields.ts",
    );
  });

  it("asks an extension to declare the packages it shares with the host as peers, optional when the main entry does not load them", () => {
    const entries = { ".": "src/index.ts", "./renderer": "src/renderer.ts" };
    const shared = ["@ptica/core", "@ptica/renderer"];
    const packages = [
      ...base,
      pkg("@ptica/renderer", { runtime: ["@ptica/core"] }),
      pkg("@ptica/extension-a", { runtime: shared, dev: shared }, entries),
      pkg("@ptica/extension-b", { runtime: shared, peers: shared }, entries),
      pkg("@ptica/extension-c", { runtime: shared, peers: shared, dev: shared }, entries),
      pkg("@ptica/extension-d", { runtime: shared, peers: ["@ptica/core"], optional: ["@ptica/renderer"], dev: shared }, entries),
    ];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/renderer/src/index.ts", "@ptica/core"),
      ...["a", "b", "c", "d"].flatMap((id) => [
        edge(`packages/extension-${id}/src/index.ts`, "@ptica/core"),
        edge(`packages/extension-${id}/src/renderer.ts`, "@ptica/renderer"),
      ]),
    ];
    expect(dependencyViolations(packages, edges)).toEqual([
      "@ptica/extension-a: declare @ptica/core as a peerDependency and a devDependency, so that the host installs one copy",
      "@ptica/extension-a: declare @ptica/renderer as a peerDependency and a devDependency, so that the host installs one copy",
      "@ptica/extension-b: declare @ptica/core as a peerDependency and a devDependency, so that the host installs one copy",
      "@ptica/extension-b: declare @ptica/renderer as a peerDependency and a devDependency, so that the host installs one copy",
      "@ptica/extension-b: the main entry does not load the peer @ptica/renderer. Make it optional in peerDependenciesMeta.",
      "@ptica/extension-c: the main entry does not load the peer @ptica/renderer. Make it optional in peerDependenciesMeta.",
    ]);
  });

  it("lets only the renderer and UI entries load an optional peer, and only the one their hosts install", () => {
    const optional = ["@ptica/canvas", "@ptica/editor-ui", "@ptica/renderer", "@ptica/sdk"];
    const packages = [
      ...base,
      ...optional.map((name) => pkg(name, { runtime: ["@ptica/core"] })),
      pkg(
        "@ptica/extension-a",
        { runtime: ["@ptica/core", ...optional], peers: ["@ptica/core"], optional, dev: ["@ptica/core", ...optional] },
        { ".": "src/index.ts", "./renderer": "src/renderer.ts", "./ui": "src/ui.ts" },
      ),
    ];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      ...optional.map((name) => edge(`packages/${name.slice("@ptica/".length)}/src/index.ts`, "@ptica/core")),
      edge("packages/extension-a/src/index.ts", "@ptica/core"),
      // Types of an optional peer cost nothing at run time.
      edge("packages/extension-a/src/index.ts", "@ptica/sdk", "source", true),
      edge("packages/extension-a/src/renderer.ts", "@ptica/renderer"),
      edge("packages/extension-a/src/ui.ts", "@ptica/renderer"),
      edge("packages/extension-a/src/ui.ts", "@ptica/editor-ui"),
      edge("packages/extension-a/src/ui.ts", "@ptica/canvas", "source", true),
    ];
    expect(dependencyViolations(packages, edges)).toEqual([]);
    const loading = [
      edge("packages/extension-a/src/index.ts", "@ptica/renderer"),
      edge("packages/extension-a/src/renderer.ts", "@ptica/sdk"),
      edge("packages/extension-a/src/ui.ts", "@ptica/canvas"),
    ];
    expect(dependencyViolations(packages, [...edges, ...loading])).toEqual([
      "@ptica/extension-a: the entry point . loads the optional peer @ptica/renderer through packages/extension-a/src/index.ts. Import it only for types.",
      "@ptica/extension-a: the entry point ./renderer loads the optional peer @ptica/sdk through packages/extension-a/src/renderer.ts. Import it only for types.",
      "@ptica/extension-a: the entry point ./ui loads the optional peer @ptica/canvas through packages/extension-a/src/ui.ts. Import it only for types.",
    ]);
  });

  it("DOM上の編集部品が拡張に依存すると失敗する", () => {
    const packages = [...base, pkg("@ptica/extension-a"), pkg("@ptica/canvas", { runtime: ["@ptica/extension-a"] })];
    const found = dependencyViolations(packages, [edge("packages/canvas/src/index.ts", "@ptica/extension-a")]);
    expect(found).toContain("@ptica/canvas: do not depend on the extension @ptica/extension-a");
    expect(found).toContain("packages/canvas/src/index.ts: do not import the extension @ptica/extension-a");
  });

  it("fails when a package other than the apps and the extensions depends on an extension", () => {
    // A package that the workspace does not have yet stays free of extensions too.
    for (const name of [
      "@ptica/ooxml",
      "@ptica/renderer",
      "@ptica/llm-tools",
      "@ptica/sdk",
      "@ptica/host-tools",
      "@ptica/editor-ui",
      "@ptica/new",
    ]) {
      const dir = `packages/${name.slice("@ptica/".length)}/src/index.ts`;
      const packages = [...base, pkg("@ptica/extension-a"), pkg(name, { runtime: ["@ptica/extension-a"] })];
      const found = dependencyViolations(packages, [edge(dir, "@ptica/extension-a")]);
      expect(found).toContain(`${name}: do not depend on the extension @ptica/extension-a`);
      expect(found).toContain(`${dir}: do not import the extension @ptica/extension-a`);
    }
  });

  it("treats the example packages as extensions", () => {
    const packages = [...base, pkg("@ptica/example-kpi"), pkg("@ptica/sdk", { runtime: ["@ptica/example-kpi"] })];
    const found = dependencyViolations(packages, [edge("packages/sdk/src/index.ts", "@ptica/example-kpi")]);
    expect(found).toContain("@ptica/sdk: do not depend on the extension @ptica/example-kpi");
    expect(found).toContain("packages/sdk/src/index.ts: do not import the extension @ptica/example-kpi");
  });

  it("fails when document depends on ooxml, directly or through another package", () => {
    const ooxml = pkg("@ptica/ooxml", { runtime: ["@ptica/core"] });
    const direct = [...base, ooxml, pkg("@ptica/document", { runtime: ["@ptica/core", "@ptica/ooxml"] })];
    expect(dependencyViolations(direct, [])).toContain("@ptica/document: must not depend on @ptica/ooxml (@ptica/document → @ptica/ooxml)");
    const through = [
      ...base,
      ooxml,
      pkg("@ptica/renderer", { runtime: ["@ptica/ooxml"] }),
      pkg("@ptica/document", { runtime: ["@ptica/renderer"] }),
    ];
    expect(dependencyViolations(through, [])).toContain(
      "@ptica/document: must not depend on @ptica/ooxml (@ptica/document → @ptica/renderer → @ptica/ooxml)",
    );
    // An optional peer, which a package imports only for types, still makes the declarations of document name ooxml.
    const optional = [...base, ooxml, pkg("@ptica/document", { runtime: ["@ptica/core", "@ptica/ooxml"], optional: ["@ptica/ooxml"] })];
    expect(dependencyViolations(optional, [])).toContain(
      "@ptica/document: must not depend on @ptica/ooxml (@ptica/document → @ptica/ooxml)",
    );
    // Tests may still read and write PPTX through devDependencies.
    const dev = [...base, ooxml, pkg("@ptica/document", { runtime: ["@ptica/core"], dev: ["@ptica/ooxml"] })];
    expect(dependencyViolations(dev, []).filter((f) => f.includes("must not depend"))).toEqual([]);
  });

  it("applies the rules to a dependency that installs a workspace package under another name", () => {
    const dir = workspace({
      "packages/drawingml/package.json": manifest("@ptica/drawingml"),
      "packages/vega-runtime/package.json": manifest("@ptica/vega-runtime"),
      "packages/extension-a/package.json": manifest("@ptica/extension-a"),
      "packages/ooxml/package.json": manifest("@ptica/ooxml"),
      "packages/core/package.json": manifest("@ptica/core", { "@ptica/drawingml": "workspace:*", vega: "workspace:@ptica/vega-runtime@*" }),
      "packages/core/src/index.ts": 'import "@ptica/drawingml";\nimport { View } from "vega";\n',
      "packages/canvas/package.json": manifest("@ptica/canvas", { office: "workspace:@ptica/extension-a@*" }),
      "packages/canvas/src/index.ts": 'import { panel } from "office/ui";\n',
      "packages/document/package.json": manifest("@ptica/document", { pptx: "workspace:@ptica/ooxml@*" }),
    });
    expect(violationsIn(dir).sort()).toEqual([
      "@ptica/canvas: do not depend on the extension @ptica/extension-a",
      "@ptica/core: may depend only on [@ptica/drawingml] (@ptica/vega-runtime)",
      "@ptica/document: declares unused workspace dependency @ptica/ooxml",
      "@ptica/document: must not depend on @ptica/ooxml (@ptica/document → @ptica/ooxml)",
      "packages/canvas/src/index.ts: do not import the extension @ptica/extension-a",
    ]);
  });

  it("asks for an optional peer dependency when source files import a package only for types", () => {
    const packages = [
      ...base,
      pkg("@ptica/sdk", { runtime: ["@ptica/core"] }),
      pkg("@ptica/extension-a", { runtime: ["@ptica/core", "@ptica/sdk"], peers: ["@ptica/core"], dev: ["@ptica/core"] }),
      pkg("@ptica/extension-b", {
        runtime: ["@ptica/core", "@ptica/sdk"],
        peers: ["@ptica/core"],
        optional: ["@ptica/sdk"],
        dev: ["@ptica/core"],
      }),
      { ...pkg("@ptica/playground", { runtime: ["@ptica/core"], references: [] }), dir: "apps/playground" },
    ];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/sdk/src/index.ts", "@ptica/core"),
      edge("packages/extension-a/src/index.ts", "@ptica/core"),
      edge("packages/extension-a/src/index.ts", "@ptica/sdk", "source", true),
      // A test that loads the package does not count: only what the package loads installs with it.
      edge("packages/extension-a/src/index.unit.test.ts", "@ptica/sdk", "test"),
      edge("packages/extension-b/src/index.ts", "@ptica/core"),
      edge("packages/extension-b/src/index.ts", "@ptica/sdk", "source", true),
      // An app installs its own dependencies, so it may keep a type-only dependency.
      edge("apps/playground/src/main.ts", "@ptica/core", "source", true),
    ];
    expect(dependencyViolations(packages, edges)).toEqual([
      "@ptica/extension-a: imports @ptica/sdk only for types. Declare it as an optional peerDependency, which installs nothing.",
    ]);
  });

  it("matches the root tsconfig.json references and devDependencies to the packages", () => {
    const dir = workspace({
      "package.json": { name: "root", devDependencies: { "@ptica/core": "workspace:*", "@ptica/zip": "workspace:*" } },
      "tsconfig.json": { references: [{ path: "packages/core" }, { path: "./packages/zip" }, { path: "packages/removed" }] },
      "packages/core/package.json": manifest("@ptica/core"),
      "packages/core/tsconfig.json": {},
      "packages/zip/package.json": manifest("@ptica/zip"),
      "packages/zip/tsconfig.json": {},
      "packages/canvas/package.json": manifest("@ptica/canvas"),
      "packages/canvas/tsconfig.json": {},
      // A package without a tsconfig.json has nothing for tsc -b to build, and the apps are checked with tsc -p.
      "packages/vega-runtime/package.json": manifest("@ptica/vega-runtime"),
      "apps/playground/package.json": manifest("@ptica/playground"),
      "apps/playground/tsconfig.json": {},
      "tests/canvas.integration.test.ts": 'import { Editor } from "@ptica/core";\nimport { SlideCanvas } from "@ptica/canvas";\n',
      "tools/check.ts": 'import "@ptica/core/engine";\n',
    });
    expect(rootViolations(dir, workspacePackages(dir)).sort()).toEqual([
      "package.json: declares unused workspace devDependency @ptica/zip",
      "package.json: the root's tests and tools import @ptica/canvas, which devDependencies do not declare",
      "tsconfig.json: packages/removed in references is not a package with a tsconfig.json",
      "tsconfig.json: references do not include packages/canvas",
    ]);
  });

  it("reports app dependencies that only tests and decks use, or that nothing uses", () => {
    const app = {
      ...pkg("@ptica/playground", { runtime: ["@ptica/core", "@ptica/renderer", "@ptica/drawingml"], references: [] }),
      dir: "apps/playground",
    };
    const packages = [...base, pkg("@ptica/renderer", { runtime: ["@ptica/core"] }), app];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/renderer/src/index.ts", "@ptica/core"),
      edge("apps/playground/server.ts", "@ptica/core"),
      edge("apps/playground/src/main.test.ts", "@ptica/renderer", "test"),
    ];
    const found = dependencyViolations(packages, edges);
    expect(found).toContain("@ptica/playground: declares unused workspace dependency @ptica/renderer");
    expect(found).toContain("@ptica/playground: declares unused workspace dependency @ptica/drawingml");
    expect(found).not.toContain("@ptica/playground: declares unused workspace dependency @ptica/core");
  });

  it("宣言のない import・別パッケージへの相対 import・references の不一致を検出する", () => {
    const packages = [...base, pkg("@ptica/renderer", { runtime: ["@ptica/core"], references: ["@ptica/core", "@ptica/drawingml"] })];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/renderer/src/index.ts", "@ptica/core"),
      edge("packages/renderer/src/index.ts", "@ptica/drawingml"),
      {
        file: "packages/renderer/src/a.ts",
        role: "source" as const,
        specifier: "../../core/src/x.ts",
        typeOnly: false,
        resolved: "packages/core/src/x.ts",
        target: "@ptica/core",
      },
      edge("packages/renderer/src/a.unit.test.ts", "@ptica/drawingml", "test"),
      {
        file: "packages/renderer/examples/deck.ts",
        role: "example" as const,
        specifier: "../../drawingml/src/x.ts",
        typeOnly: false,
        resolved: "packages/drawingml/src/x.ts",
        target: "@ptica/drawingml",
      },
    ];
    const found = dependencyViolations(packages, edges);
    expect(found).toContain("packages/renderer/src/index.ts: imports @ptica/drawingml, which package.json does not declare");
    expect(found).toContain("packages/renderer/src/a.ts: imports a file of another package by relative path (../../core/src/x.ts)");
    expect(found).toContain("@ptica/renderer: @ptica/drawingml in tsconfig.json references is not in dependencies");
    expect(found).toContain("packages/renderer/src/a.unit.test.ts: imports @ptica/drawingml, which package.json does not declare");
    expect(found).toContain("packages/renderer/examples/deck.ts: imports @ptica/drawingml, which package.json does not declare");
    expect(dependencyViolations(packages, edges, ["source"])).not.toContain(
      "packages/renderer/src/a.unit.test.ts: imports @ptica/drawingml, which package.json does not declare",
    );
  });

  it("reads the imports of JavaScript sources, and asks a package without a tsconfig.json for no references", () => {
    const files = {
      "packages/drawingml/package.json": manifest("@ptica/drawingml"),
      "packages/core/package.json": manifest("@ptica/core"),
      "packages/core/tsconfig.json": {},
      "packages/runtime/src/index.js": 'export { a } from "./a.mjs";\n',
      "packages/runtime/src/a.mjs": 'import { OperationError } from "@ptica/core";\n',
      "packages/runtime/src/b.cjs": 'const { OperationError } = require("x"); import("@ptica/drawingml");\n',
      "packages/runtime/src/index.d.ts": 'export type { Deck } from "@ptica/core";\n',
    };
    const undeclared = workspace({ ...files, "packages/runtime/package.json": manifest("@ptica/runtime") });
    expect(violationsIn(undeclared)).toEqual([
      "packages/runtime/src/a.mjs: imports @ptica/core, which package.json does not declare",
      "packages/runtime/src/b.cjs: imports @ptica/drawingml, which package.json does not declare",
    ]);
    const declared = workspace({
      ...files,
      "packages/runtime/package.json": manifest("@ptica/runtime", { "@ptica/core": "workspace:*", "@ptica/drawingml": "workspace:*" }),
    });
    expect(violationsIn(declared)).toEqual([]);
  });

  it("reports a workspace dependency that no source file imports, which would install with the package", () => {
    const packages = [...base, pkg("@ptica/renderer", { runtime: ["@ptica/core", "@ptica/drawingml"] })];
    const edges = [
      edge("packages/core/src/index.ts", "@ptica/drawingml"),
      edge("packages/renderer/src/index.ts", "@ptica/core"),
      // A test that imports it does not count: tests use devDependencies.
      edge("packages/renderer/src/index.unit.test.ts", "@ptica/drawingml", "test"),
    ];
    expect(dependencyViolations(packages, edges)).toContain("@ptica/renderer: declares unused workspace dependency @ptica/drawingml");
  });

  it("reports internal main entries like internal subpaths", () => {
    const zip = pkg("@ptica/zip", {}, { ".": "src/index.ts" });
    const packages = [zip, pkg("@ptica/document", { runtime: ["@ptica/zip"] }), { ...pkg("vscode"), dir: "apps/vscode" }];
    const edges = [
      edge("packages/document/src/archive.ts", "@ptica/zip"),
      edge("apps/vscode/src/open.ts", "@ptica/zip"),
      {
        file: "apps/vscode/test/zip.ts",
        role: "test" as const,
        specifier: "../x.ts",
        typeOnly: false,
        resolved: "packages/zip/src/index.ts",
        target: "@ptica/zip",
      },
    ];
    expect(internalEntryImports(packages, edges, ["@ptica/zip"])).toEqual([
      "apps/vscode/src/open.ts: imports the internal entry point @ptica/zip",
      "apps/vscode/test/zip.ts: imports the internal entry point @ptica/zip",
    ]);
  });

  it("reports internal entry points imported by apps, the source of extension packages, example packages and examples", () => {
    const core = pkg("@ptica/core", { runtime: ["@ptica/drawingml"] }, { "./engine": "src/index.ts" });
    const packages = [base[0]!, core, pkg("@ptica/extension-a"), pkg("@ptica/example-a"), { ...pkg("vscode"), dir: "apps/vscode" }];
    const relative = (file: string, resolved: string): ImportEdge => ({
      file,
      role: "test",
      specifier: "../x.ts",
      typeOnly: false,
      resolved,
      target: "@ptica/core",
    });
    const edges = [
      edge("packages/extension-a/src/index.ts", "@ptica/core/engine"),
      edge("packages/extension-a/src/index.unit.test.ts", "@ptica/core/engine", "test"),
      edge("packages/core/src/x.unit.test.ts", "@ptica/core/engine", "test"),
      edge("apps/vscode/src/webview.ts", "@ptica/core/engine"),
      edge("packages/example-a/src/index.ts", "@ptica/core/engine"),
      edge("packages/extension-a/examples/deck.ts", "@ptica/core/engine", "example"),
      edge("apps/vscode/src/host.ts", "@ptica/core"),
      relative("apps/vscode/test/suite.ts", "packages/core/src/index.ts"),
      relative("apps/vscode/test/other.ts", "packages/core/src/basic.ts"),
    ];
    expect(internalEntryImports(packages, edges, ["@ptica/core/engine"])).toEqual([
      "packages/extension-a/src/index.ts: imports the internal entry point @ptica/core/engine",
      "apps/vscode/src/webview.ts: imports the internal entry point @ptica/core/engine",
      "packages/example-a/src/index.ts: imports the internal entry point @ptica/core/engine",
      "packages/extension-a/examples/deck.ts: imports the internal entry point @ptica/core/engine",
      "apps/vscode/test/suite.ts: imports the internal entry point @ptica/core/engine",
    ]);
  });

  it("reports tests that import package source files by relative path, and allowances no test needs", () => {
    // The specifiers are built at run time, so that this file does not import what it describes.
    const [up, here] = ["..", "."];
    const dir = workspace({
      "tests/a.integration.test.ts": [
        'import { Editor } from "@ptica/core/engine";',
        `import { parse } from "${up}/packages/core/src/parse.ts";`,
        `import { PptxPackage } from "${up}/packages/ooxml/src/import/index.ts";`,
        `import { chartDeck } from "${up}/packages/ooxml/examples/chart-deck.ts";`,
        // Code that a test bundles from the root.
        `const bundle = 'import { renderSlide } from "${here}/packages/renderer/src/adapter.ts";';`,
      ].join("\n"),
    });
    const allowed = { "packages/ooxml/src/import/index.ts": "reason", "packages/zip/src/index.ts": "reason" };
    expect(testSourceImports(dir, allowed)).toEqual([
      "tests/a.integration.test.ts: imports ../packages/core/src/parse.ts by relative path. Import the package entry instead.",
      "tests/a.integration.test.ts: imports ./packages/renderer/src/adapter.ts by relative path. Import the package entry instead.",
      "packages/zip/src/index.ts: no test imports it any more",
    ]);
  });

  it("reads the specifiers of imports, exports and dynamic imports, and which of them TypeScript erases", () => {
    const text = [
      'import { a } from "@ptica/core";',
      'import type { B } from "@ptica/core/engine";',
      'export * from "./model.ts";',
      'import "./side-effect.ts";',
      'const m = await import("@ptica/renderer");',
      "import {\n  c,\n  d,\n} from '@ptica/ooxml';",
      'export type { E } from "./types.ts";',
      // verbatimModuleSyntax keeps this import as import {} from "@ptica/canvas", which loads the module.
      'import { type F } from "@ptica/canvas";',
    ].join("\n");
    expect(parseImports(text)).toEqual([
      { specifier: "@ptica/core", typeOnly: false },
      { specifier: "@ptica/core/engine", typeOnly: true },
      { specifier: "./model.ts", typeOnly: false },
      { specifier: "./side-effect.ts", typeOnly: false },
      { specifier: "@ptica/renderer", typeOnly: false },
      { specifier: "@ptica/ooxml", typeOnly: false },
      { specifier: "./types.ts", typeOnly: true },
      { specifier: "@ptica/canvas", typeOnly: false },
    ]);
  });
});

it("ワークスペースの本体コード・試験・作例が依存の方針を守る", () => {
  const packages = workspacePackages(root);
  expect(packages.map((p) => p.name)).toContain("@ptica/core");
  const edges = importEdges(root, packages);
  expect(edges.length).toBeGreaterThan(0);
  // The Vega-Lite extension installs @ptica/vega-runtime as vega, so the rules see that edge too.
  expect(edges).toContainEqual(
    expect.objectContaining({ file: "packages/extension-vega-lite/src/renderer.ts", target: "@ptica/vega-runtime" }),
  );
  // @ptica/vega-runtime is written in JavaScript.
  expect(edges).toContainEqual(expect.objectContaining({ file: "packages/vega-runtime/src/voronoi.js", target: "@ptica/core" }));
  // Tests and examples that use higher layers declare them in devDependencies too, which keeps the direction visible.
  expect(dependencyViolations(packages, edges)).toEqual([]);
  expect(rootViolations(root, packages)).toEqual([]);
});

it("keeps apps, extensions, example packages and examples off internal entry points", () => {
  const internal = internalEntries();
  expect(internal).toEqual(expect.arrayContaining(["@ptica/core/engine", "@ptica/zip"]));
  const packages = workspacePackages(root);
  // Extension authors outside the repository cannot use these entries, so the first-party extensions do without them too.
  expect(internalEntryImports(packages, importEdges(root, packages), internal)).toEqual([]);
});

// The package source files that tests under tests/ still import by relative path, because no entry exports what they read.
const TEST_SOURCE_IMPORTS = {
  "packages/ooxml/src/import/index.ts": "The import checks count the parts that the PPTX reader opens through PptxPackage.",
  "packages/renderer/src/style.ts": "The visual checks list the font families that the renderer asks for with fontName.",
  "packages/editor-ui/src/shape-gallery.ts": "The PowerPoint shape reference deck lays out the gallery's SHAPE_CATALOG in its order.",
};

it("keeps the root's tests on package entries", () => {
  expect(testSourceImports(root, TEST_SOURCE_IMPORTS)).toEqual([]);
});
