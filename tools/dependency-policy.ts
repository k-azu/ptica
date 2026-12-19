// Compare workspace imports and TypeScript references with the dependencies declared by each package, enforce the
// direction of the layers, and keep the apps, the extensions and the examples off internal entry points.
// The dependency-policy integration tests call these checks during `pnpm test`.

import { existsSync, globSync, readFileSync } from "node:fs";
import { dirname, posix, relative, resolve } from "node:path";

export interface WorkspacePackage {
  /** The directory relative to the repository root, such as packages/core. */
  dir: string;
  name: string;
  /** dependencies and peerDependencies, which resolve at run time. A renamed dependency counts as the package it installs. */
  runtime: Set<string>;
  /** The dependencies that peerDependenciesMeta makes optional. */
  optional: Set<string>;
  dev: Set<string>;
  /**
   * Dependencies that install a workspace package under another name, from the name that code imports to the package:
   * "vega": "workspace:@ptica/vega-runtime@*" maps vega to @ptica/vega-runtime.
   */
  aliases: Map<string, string>;
  /** Whether the package has a tsconfig.json, which tsc -b builds and references can point to. */
  project: boolean;
  /** The files of the exports, by public path ("." or "./ui"), relative to the repository root. */
  exports: Map<string, string>;
  /** The packages that the references of tsconfig.json point to. */
  references: Set<string>;
}

export type FileRole = "source" | "test" | "example";

export interface ImportEdge {
  /** リポジトリ相対の import 元ファイル。 */
  file: string;
  role: FileRole;
  /** import した指定子（@ptica/core/engine、./model.ts など）。 */
  specifier: string;
  /** ワークスペース内のパッケージを指すときのパッケージ名。 */
  target?: string;
  /** 相対 import の解決先（リポジトリ相対）。 */
  resolved?: string;
}

/** The package.json of a directory, with the references left empty. */
function readPackage(root: string, dir: string): WorkspacePackage {
  const json = JSON.parse(readFileSync(resolve(root, dir, "package.json"), "utf8"));
  const aliases = new Map<string, string>();
  for (const [key, spec] of Object.entries({ ...json.dependencies, ...json.peerDependencies, ...json.devDependencies })) {
    const installed = /^workspace:((?:@[^/@]+\/)?[^@]+)@/.exec(String(spec))?.[1];
    if (installed && installed !== key) aliases.set(key, installed);
  }
  const keys = (value: unknown) => Object.keys((value ?? {}) as object).map((key) => aliases.get(key) ?? key);
  const exports = new Map<string, string>();
  const raw = json.exports;
  if (typeof raw === "string") exports.set(".", posix.join(dir, raw));
  else for (const [path, target] of Object.entries(raw ?? {})) if (typeof target === "string") exports.set(path, posix.join(dir, target));
  return {
    dir,
    name: json.name as string,
    runtime: new Set([...keys(json.dependencies), ...keys(json.peerDependencies)]),
    optional: new Set(
      Object.entries(json.peerDependenciesMeta ?? {}).flatMap(([name, meta]) =>
        (meta as { optional?: boolean }).optional ? [aliases.get(name) ?? name] : [],
      ),
    ),
    dev: new Set(keys(json.devDependencies)),
    aliases,
    project: existsSync(resolve(root, dir, "tsconfig.json")),
    exports,
    references: new Set<string>(),
  };
}

export function workspacePackages(root: string): WorkspacePackage[] {
  return globSync(["packages/*/package.json", "apps/*/package.json"], { cwd: root })
    .map((file) => posix.dirname(file.replaceAll("\\", "/")))
    .sort()
    .map((dir) => readPackage(root, dir))
    .map((pkg, _, all) => {
      if (!pkg.project) return pkg;
      // tsconfig.json files are plain JSON without comments.
      const json = JSON.parse(readFileSync(resolve(root, pkg.dir, "tsconfig.json"), "utf8")) as { references?: { path: string }[] };
      for (const { path } of json.references ?? []) {
        const dir = posix.normalize(posix.join(pkg.dir, path));
        const target = all.find((other) => other.dir === dir);
        if (target) pkg.references.add(target.name);
      }
      return pkg;
    });
}

const IMPORT =
  /(?:^|[^\w.$])(?:import|export)\s*(?:type\s+)?(?:[\w*${}\s,]+?\s+from\s+)?["']([^"']+)["']|(?:^|[^\w.$])import\s*\(\s*["']([^"']+)["']\s*\)/g;

/** 文字列・コメントを厳密に読まない近似。テンプレート文字列内のコードも import として数える。 */
export function importSpecifiers(text: string): string[] {
  const found: string[] = [];
  for (const match of text.matchAll(IMPORT)) found.push((match[1] ?? match[2])!);
  return found;
}

function role(path: string): FileRole {
  if (/\.test\.ts$/.test(path) || /\/test\//.test(path)) return "test";
  // The playground's decks are sample documents that its development server can open.
  if (/^packages\/[^/]+\/examples\//.test(path) || /^apps\/[^/]+\/decks\//.test(path)) return "example";
  return "source";
}

export function importEdges(root: string, packages: WorkspacePackage[]): ImportEdge[] {
  const names = packages.map((pkg) => pkg.name).sort((a, b) => b.length - a.length);
  const edges: ImportEdge[] = [];
  for (const pkg of packages) {
    // An app may also keep entry files, such as a development server, next to its package.json.
    const patterns = [`${pkg.dir}/src/**/*.{ts,tsx,mts}`, `${pkg.dir}/examples/**/*.ts`, `${pkg.dir}/test/**/*.ts`];
    if (isApp(pkg)) patterns.push(`${pkg.dir}/*.{ts,mts}`, `${pkg.dir}/decks/**/*.ts`);
    const files = globSync(patterns, { cwd: root })
      .map((file) => file.replaceAll("\\", "/"))
      .filter((file) => !file.includes("/node_modules/") && !file.endsWith(".d.ts"))
      .sort();
    for (const file of files) {
      for (const specifier of importSpecifiers(readFileSync(resolve(root, file), "utf8"))) {
        const edge: ImportEdge = { file, role: role(file), specifier };
        if (specifier.startsWith(".")) {
          edge.resolved = relative(root, resolve(root, dirname(file), specifier)).replaceAll("\\", "/");
          const owner = packages.find((other) => edge.resolved!.startsWith(`${other.dir}/`));
          if (owner && owner !== pkg) edge.target = owner.name;
        } else {
          const within = (name: string) => specifier === name || specifier.startsWith(`${name}/`);
          const target = [...pkg.aliases].find(([alias]) => within(alias))?.[1] ?? names.find(within);
          if (target) edge.target = target;
        }
        edges.push(edge);
      }
    }
  }
  return edges;
}

/** 本体コードの公開入口から、相対 import を辿って届くファイルの集合。 */
export function reachableFiles(entry: string, edges: ImportEdge[]): Set<string> {
  const byFile = new Map<string, ImportEdge[]>();
  for (const edge of edges)
    if (edge.role === "source" && edge.resolved && !edge.target) byFile.set(edge.file, [...(byFile.get(edge.file) ?? []), edge]);
  const seen = new Set<string>();
  const stack = [entry];
  while (stack.length > 0) {
    const file = stack.pop()!;
    if (seen.has(file)) continue;
    seen.add(file);
    for (const edge of byFile.get(file) ?? []) stack.push(edge.resolved!);
  }
  return seen;
}

const UI_ONLY = "@ptica/editor-ui";
// Packages that hosts combine with extensions of their choice. They work through the extension points and leave the
// choice of extensions to the host: the editing parts on the DOM, the document archive, the PPTX reader and writer,
// the renderer, the AI tools and the SDK that assembles them. Their tests may still use extensions.
const EXTENSION_FREE = [
  "@ptica/canvas",
  "@ptica/interaction",
  "@ptica/text-editor",
  "@ptica/document",
  "@ptica/ooxml",
  "@ptica/renderer",
  "@ptica/llm-tools",
  "@ptica/sdk",
];
// The lowest layer. core depends only on drawingml; drawingml and zip depend on nothing in the workspace.
const BASE: Record<string, string[]> = { "@ptica/drawingml": [], "@ptica/zip": [], "@ptica/core": ["@ptica/drawingml"] };
// Packages that must not depend on others, directly or through their runtime dependencies. The .ptica archive stays
// independent of the PPTX reader and writer.
const NEVER_REACHES: Record<string, string[]> = { "@ptica/document": ["@ptica/ooxml"] };

const isApp = (pkg: WorkspacePackage) => pkg.dir.startsWith("apps/");
// The example packages (example-kpi, example-text-card) are extensions as well: hosts add them with createSlideSdk.
const isExtension = (name: string) => /^@ptica\/(?:extension|example)-/.test(name);

/** roles で import と宣言を照合するファイルの種類を選ぶ。試験・作例は devDependencies も宣言として数える。 */
export function dependencyViolations(
  packages: WorkspacePackage[],
  edges: ImportEdge[],
  roles: readonly FileRole[] = ["source", "test", "example"],
): string[] {
  const failures: string[] = [];
  const byName = new Map(packages.map((pkg) => [pkg.name, pkg]));
  for (const pkg of packages) {
    const workspace = (deps: Set<string>) => [...deps].filter((name) => byName.has(name));
    const runtime = workspace(pkg.runtime);
    // 1. 宣言の向き
    if (pkg.name in BASE) {
      const extra = runtime.filter((name) => !BASE[pkg.name]!.includes(name));
      if (extra.length > 0) failures.push(`${pkg.name}: may depend only on [${BASE[pkg.name]!.join(", ")}] (${extra.join(", ")})`);
    }
    if (!isApp(pkg) && pkg.name !== UI_ONLY && pkg.runtime.has(UI_ONLY) && !pkg.optional.has(UI_ONLY))
      failures.push(`${pkg.name}: ${UI_ONLY} is a reference implementation. Outside apps, make it an optional peerDependency.`);
    if (EXTENSION_FREE.includes(pkg.name))
      for (const name of runtime.filter(isExtension)) failures.push(`${pkg.name}: do not depend on the extension ${name}`);
    for (const name of NEVER_REACHES[pkg.name] ?? []) {
      const path = runtimePath(byName, pkg.name, name);
      if (path) failures.push(`${pkg.name}: must not depend on ${name} (${path.join(" → ")})`);
    }
    // 2. tsc -b references and the runtime workspace dependencies match the packages that source files import (tests
    // excluded). Apps are type-checked with tsc -p, where references only order the builds they need first.
    const imported = new Set(
      edges.flatMap((edge) =>
        edge.role === "source" && edge.target && edge.target !== pkg.name && edge.file.startsWith(`${pkg.dir}/`) ? [edge.target] : [],
      ),
    );
    if (!isApp(pkg)) {
      // A package without a tsconfig.json, such as @ptica/vega-runtime, ships its declarations as they are.
      for (const name of imported)
        if (byName.get(name)?.project && !pkg.references.has(name))
          failures.push(`${pkg.name}: tsconfig.json references do not include ${name}`);
      for (const name of pkg.references)
        if (!pkg.runtime.has(name)) failures.push(`${pkg.name}: ${name} in tsconfig.json references is not in dependencies`);
    }
    // A dependency that no source file imports still installs with the package. Tests and examples use devDependencies.
    if (roles.includes("source"))
      for (const name of runtime) if (!imported.has(name)) failures.push(`${pkg.name}: declares unused workspace dependency ${name}`);
  }
  // 3. import と宣言の一致
  for (const edge of edges) {
    if (!edge.target || !roles.includes(edge.role)) continue;
    const pkg = packages.find((other) => edge.file.startsWith(`${other.dir}/`))!;
    if (edge.target === pkg.name) continue;
    // 試験・作例は別パッケージの作例などを相対パスで読んでよいが、そのパッケージへの依存は宣言する。
    if (edge.specifier.startsWith(".") && edge.role === "source") {
      failures.push(`${edge.file}: imports a file of another package by relative path (${edge.specifier})`);
      continue;
    }
    const declared = edge.role === "source" ? pkg.runtime : new Set([...pkg.runtime, ...pkg.dev]);
    if (!declared.has(edge.target)) failures.push(`${edge.file}: imports ${edge.target}, which package.json does not declare`);
    if (edge.role === "source" && EXTENSION_FREE.includes(pkg.name) && isExtension(edge.target))
      failures.push(`${edge.file}: do not import the extension ${edge.target}`);
  }
  // 4. 省略可能にした参考実装へ、ui 以外の入口から届かない。
  for (const pkg of packages) {
    if (!pkg.optional.has(UI_ONLY)) continue;
    for (const [path, entry] of pkg.exports) {
      if (path === "./ui" || path.startsWith("./ui/")) continue;
      const files = reachableFiles(entry, edges);
      for (const edge of edges)
        if (files.has(edge.file) && edge.role === "source" && edge.target === UI_ONLY)
          failures.push(`${pkg.name}: the entry point ${path} imports ${UI_ONLY} through ${edge.file}`);
    }
  }
  // 5. 本体コードの依存に循環がない。
  const visiting = new Set<string>();
  const done = new Set<string>();
  const visit = (name: string, path: string[]) => {
    if (done.has(name)) return;
    if (visiting.has(name)) {
      failures.push(`Dependency cycle: ${[...path.slice(path.indexOf(name)), name].join(" → ")}`);
      return;
    }
    visiting.add(name);
    for (const next of byName.get(name)!.runtime)
      if (byName.has(next) && !byName.get(name)!.optional.has(next)) visit(next, [...path, name]);
    visiting.delete(name);
    done.add(name);
  };
  for (const pkg of packages) visit(pkg.name, []);
  return failures;
}

/** The runtime dependency path from one workspace package to another, or undefined when it does not reach it. */
function runtimePath(byName: Map<string, WorkspacePackage>, from: string, to: string): string[] | undefined {
  const seen = new Set<string>();
  const search = (name: string, path: string[]): string[] | undefined => {
    if (name === to) return [...path, name];
    if (seen.has(name)) return undefined;
    seen.add(name);
    const pkg = byName.get(name);
    for (const next of pkg?.runtime ?? []) {
      const found = !pkg!.optional.has(next) && search(next, [...path, name]);
      if (found) return found;
    }
    return undefined;
  };
  return search(from, []);
}

/**
 * Imports of internal entry points (such as @ptica/core/engine) from code that stands for a host or an extension author:
 * the apps, the example packages, the source of the extension packages and the examples of every package. Only the other
 * packages released with an internal entry may use it. A relative import of the entry's file counts as well.
 */
export function internalEntryImports(packages: WorkspacePackage[], edges: ImportEdge[], internal: readonly string[]): string[] {
  const files = new Map(
    internal.flatMap((specifier) => {
      const owner = packages.find((pkg) => specifier === pkg.name || specifier.startsWith(`${pkg.name}/`));
      const file = owner?.exports.get(`.${specifier.slice(owner.name.length)}`);
      return file ? [[file, specifier] as const] : [];
    }),
  );
  const found = edges.flatMap((edge) => {
    const specifier = internal.includes(edge.specifier) ? edge.specifier : edge.resolved && files.get(edge.resolved);
    if (!specifier) return [];
    const pkg = packages.find((other) => edge.file.startsWith(`${other.dir}/`));
    if (!pkg) return [];
    // The tests of an extension package may use internal entries like the tests of any other package.
    const host = isApp(pkg) || pkg.name.startsWith("@ptica/example-") || edge.role === "example";
    const extension = isExtension(pkg.name) && edge.role === "source";
    return host || extension ? [`${edge.file}: imports the internal entry point ${specifier}`] : [];
  });
  return [...new Set(found)];
}
