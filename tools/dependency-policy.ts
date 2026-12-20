// Compare workspace imports and TypeScript references with the dependencies declared by each package and by the root,
// enforce the direction of the layers, keep extensions on the host's copy of the packages they share with it, keep each
// entry off the optional peers that its hosts may not install, keep the apps, the extensions and the examples off internal
// entry points, and keep the root's tests on package entries.
// The dependency-policy integration tests call these checks during `pnpm test`.

import { existsSync, globSync, readFileSync } from "node:fs";
import { dirname, posix, relative, resolve } from "node:path";

export interface WorkspacePackage {
  /** The directory relative to the repository root, such as packages/core. */
  dir: string;
  name: string;
  /** dependencies and peerDependencies, which resolve at run time. A renamed dependency counts as the package it installs. */
  runtime: Set<string>;
  /** dependencies alone, of which the package installs its own copy. The rest of runtime is peerDependencies. */
  dependencies: Set<string>;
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

export interface Import {
  /** The imported specifier, such as @ptica/core/engine or ./model.ts. */
  specifier: string;
  /** An import type or export type statement, which TypeScript erases: nothing loads at run time. */
  typeOnly: boolean;
}

export interface ImportEdge extends Import {
  /** The importing file, relative to the repository root. */
  file: string;
  role: FileRole;
  /** The workspace package that the specifier points to. */
  target?: string;
  /** Where a relative import resolves, relative to the repository root. */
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
    dependencies: new Set(keys(json.dependencies)),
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
  /(?:^|[^\w.$])(?:import|export)\s*(type\s+)?(?:[\w*${}\s,]+?\s+from\s+)?["']([^"']+)["']|(?:^|[^\w.$])import\s*\(\s*["']([^"']+)["']\s*\)/g;

/**
 * An approximation that does not parse strings and comments: code in a template string counts as an import too. An
 * import with only inline type names (import { type A }) still loads the module under verbatimModuleSyntax.
 */
export function parseImports(text: string): Import[] {
  return [...text.matchAll(IMPORT)].map((match) => ({ specifier: (match[2] ?? match[3])!, typeOnly: match[1] !== undefined }));
}

function role(path: string): FileRole {
  if (/\.test\.[cm]?[jt]sx?$/.test(path) || /\/test\//.test(path)) return "test";
  // The playground's decks are sample documents that its development server can open.
  if (/^packages\/[^/]+\/examples\//.test(path) || /^apps\/[^/]+\/decks\//.test(path)) return "example";
  return "source";
}

export function importEdges(root: string, packages: WorkspacePackage[]): ImportEdge[] {
  const names = packages.map((pkg) => pkg.name).sort((a, b) => b.length - a.length);
  const edges: ImportEdge[] = [];
  for (const pkg of packages) {
    // An app may also keep entry files, such as a development server, next to its package.json. A package may be written
    // in JavaScript, as @ptica/vega-runtime is.
    const patterns = [`${pkg.dir}/src/**/*.{ts,tsx,mts,js,mjs,cjs}`, `${pkg.dir}/examples/**/*.ts`, `${pkg.dir}/test/**/*.ts`];
    if (isApp(pkg)) patterns.push(`${pkg.dir}/*.{ts,mts}`, `${pkg.dir}/decks/**/*.ts`);
    const files = globSync(patterns, { cwd: root })
      .map((file) => file.replaceAll("\\", "/"))
      .filter((file) => !file.includes("/node_modules/") && !file.endsWith(".d.ts"))
      .sort();
    for (const file of files) {
      for (const { specifier, typeOnly } of parseImports(readFileSync(resolve(root, file), "utf8"))) {
        const edge: ImportEdge = { file, role: role(file), specifier, typeOnly };
        if (specifier.startsWith(".")) {
          edge.resolved = relative(root, resolve(root, dirname(file), specifier)).replaceAll("\\", "/");
          const owner = packages.find((other) => edge.resolved!.startsWith(`${other.dir}/`));
          if (owner && owner !== pkg) edge.target = owner.name;
        } else {
          const target = workspaceTarget(specifier, pkg, names);
          if (target) edge.target = target;
        }
        edges.push(edge);
      }
    }
  }
  return edges;
}

/** The workspace package that a bare specifier imported by a package points to, through the package's aliases too. */
function workspaceTarget(specifier: string, importer: WorkspacePackage, names: readonly string[]): string | undefined {
  const within = (name: string) => specifier === name || specifier.startsWith(`${name}/`);
  return [...importer.aliases].find(([alias]) => within(alias))?.[1] ?? names.find(within);
}

/** The files that the source of an entry reaches through relative imports, the entry included. */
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
// The packages whose registries and classes an extension shares with the host. An extension declares them as peer
// dependencies, so that the host installs one copy: a second copy of @ptica/core breaks ExtensionRegistry.combine. The
// extension's own build and tests install them through devDependencies.
const SHARED_WITH_HOST = ["@ptica/core", "@ptica/renderer"];
// The optional peers that an entry loads at run time, with the entries that may: a host that imports one of them has
// installed the peer. Other entries import optional peers only for types, and @ptica/editor-ui not even for types.
const OPTIONAL_AT_RUN_TIME: Record<string, string[]> = { [UI_ONLY]: ["./ui"], "@ptica/renderer": ["./renderer", "./ui"] };
// The lowest layer. core depends only on drawingml; drawingml and zip depend on nothing in the workspace.
const BASE: Record<string, string[]> = { "@ptica/drawingml": [], "@ptica/zip": [], "@ptica/core": ["@ptica/drawingml"] };
// Packages that must not depend on others, directly or through the packages they declare, optional peers included. The
// .ptica archive stays independent of the PPTX reader and writer.
const NEVER_REACHES: Record<string, string[]> = { "@ptica/document": ["@ptica/ooxml"] };

const isApp = (pkg: WorkspacePackage) => pkg.dir.startsWith("apps/");
// The example packages (example-kpi, example-text-card) are extensions as well: hosts add them with createSlideSdk.
const isExtension = (name: string) => /^@ptica\/(?:extension|example)-/.test(name);
// Only the apps and the extensions choose extensions. Every other package works through the extension points and leaves
// that choice to the host, so a new package starts out free of extensions. Tests may still use extensions.
const choosesExtensions = (pkg: WorkspacePackage) => isApp(pkg) || isExtension(pkg.name);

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
    if (!choosesExtensions(pkg))
      for (const name of runtime.filter(isExtension)) failures.push(`${pkg.name}: do not depend on the extension ${name}`);
    for (const name of NEVER_REACHES[pkg.name] ?? []) {
      const path = runtimePath(byName, pkg.name, name);
      if (path) failures.push(`${pkg.name}: must not depend on ${name} (${path.join(" → ")})`);
    }
    if (isExtension(pkg.name))
      for (const name of SHARED_WITH_HOST.filter((shared) => pkg.runtime.has(shared)))
        if (pkg.dependencies.has(name) || !pkg.dev.has(name))
          failures.push(`${pkg.name}: declare ${name} as a peerDependency and a devDependency, so that the host installs one copy`);
    // A host that imports only the main entry installs the required peers alone.
    const main = pkg.exports.get(".");
    if (main && !isApp(pkg)) {
      const loaded = loadedPackages(main, edges);
      for (const name of runtime)
        if (!pkg.dependencies.has(name) && !pkg.optional.has(name) && !loaded.has(name))
          failures.push(`${pkg.name}: the main entry does not load the peer ${name}. Make it optional in peerDependenciesMeta.`);
    }
    // 2. tsc -b references and the runtime workspace dependencies match the packages that source files import (tests
    // excluded). Apps are type-checked with tsc -p, where references only order the builds they need first.
    const own = edges.filter(
      (edge) => edge.role === "source" && edge.target && edge.target !== pkg.name && edge.file.startsWith(`${pkg.dir}/`),
    );
    const imported = new Set(own.map((edge) => edge.target!));
    // A package without a tsconfig.json, such as @ptica/vega-runtime, ships its declarations as they are.
    if (!isApp(pkg) && pkg.project) {
      for (const name of imported)
        if (byName.get(name)?.project && !pkg.references.has(name))
          failures.push(`${pkg.name}: tsconfig.json references do not include ${name}`);
      for (const name of pkg.references)
        if (!pkg.runtime.has(name)) failures.push(`${pkg.name}: ${name} in tsconfig.json references is not in dependencies`);
    }
    // A dependency that no source file imports still installs with the package. Tests and examples use devDependencies.
    if (roles.includes("source"))
      for (const name of runtime) if (!imported.has(name)) failures.push(`${pkg.name}: declares unused workspace dependency ${name}`);
    // Nothing loads a package that source files import only for types, so a published package declares it as an
    // optional peer dependency: it installs nothing, and a host that uses those types has it already.
    if (!isApp(pkg)) {
      const loaded = new Set(own.flatMap((edge) => (edge.typeOnly ? [] : [edge.target!])));
      for (const name of imported)
        if (!loaded.has(name) && pkg.runtime.has(name) && !pkg.optional.has(name))
          failures.push(`${pkg.name}: imports ${name} only for types. Declare it as an optional peerDependency, which installs nothing.`);
    }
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
    if (edge.role === "source" && !choosesExtensions(pkg) && isExtension(edge.target))
      failures.push(`${edge.file}: do not import the extension ${edge.target}`);
  }
  // 4. An entry loads an optional peer only where OPTIONAL_AT_RUN_TIME allows it, and reaches @ptica/editor-ui only from ./ui.
  for (const pkg of packages)
    for (const [path, entry] of pkg.exports) {
      const files = reachableFiles(entry, edges);
      for (const edge of edges) {
        if (!files.has(edge.file) || edge.role !== "source" || !edge.target || !pkg.optional.has(edge.target)) continue;
        if ((OPTIONAL_AT_RUN_TIME[edge.target] ?? []).some((allowed) => path === allowed || path.startsWith(`${allowed}/`))) continue;
        if (edge.target === UI_ONLY) failures.push(`${pkg.name}: the entry point ${path} imports ${UI_ONLY} through ${edge.file}`);
        else if (!edge.typeOnly)
          failures.push(
            `${pkg.name}: the entry point ${path} loads the optional peer ${edge.target} through ${edge.file}. Import it only for types.`,
          );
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

/** The workspace packages that the source of an entry loads at run time. */
function loadedPackages(entry: string, edges: ImportEdge[]): Set<string> {
  const files = reachableFiles(entry, edges);
  return new Set(
    edges.flatMap((edge) => (files.has(edge.file) && edge.role === "source" && edge.target && !edge.typeOnly ? [edge.target] : [])),
  );
}

/** The path of declared dependencies from one workspace package to another, or undefined when it does not reach it. */
function runtimePath(byName: Map<string, WorkspacePackage>, from: string, to: string): string[] | undefined {
  const seen = new Set<string>();
  const search = (name: string, path: string[]): string[] | undefined => {
    if (name === to) return [...path, name];
    if (seen.has(name)) return undefined;
    seen.add(name);
    const pkg = byName.get(name);
    for (const next of pkg?.runtime ?? []) {
      const found = search(next, [...path, name]);
      if (found) return found;
    }
    return undefined;
  };
  return search(from, []);
}

/**
 * The two lists of packages at the root, which tsc and pnpm read as written. tsc -b builds only the projects that the
 * root tsconfig.json reaches, so it references every package that has a tsconfig.json; the apps are checked with tsc -p.
 * The root devDependencies declare the workspace packages that the TypeScript files of the root's tests and tools import,
 * which tsc -p tools, Vitest and the scripts resolve from the root.
 */
export function rootViolations(root: string, packages: WorkspacePackage[]): string[] {
  const failures: string[] = [];
  const projects = packages.filter((pkg) => pkg.project && !isApp(pkg)).map((pkg) => pkg.dir);
  const tsconfig = JSON.parse(readFileSync(resolve(root, "tsconfig.json"), "utf8")) as { references?: { path: string }[] };
  const references = (tsconfig.references ?? []).map(({ path }) => posix.normalize(path));
  for (const dir of projects) if (!references.includes(dir)) failures.push(`tsconfig.json: references do not include ${dir}`);
  for (const dir of references)
    if (!projects.includes(dir)) failures.push(`tsconfig.json: ${dir} in references is not a package with a tsconfig.json`);
  const manifest = readPackage(root, ".");
  const names = packages.map((pkg) => pkg.name).sort((a, b) => b.length - a.length);
  const imported = new Set(
    globSync(["tests/**/*.ts", "tools/**/*.ts", "*.ts"], { cwd: root })
      .filter((file) => !file.replaceAll("\\", "/").includes("node_modules/"))
      .flatMap((file) => parseImports(readFileSync(resolve(root, file), "utf8")))
      .flatMap(({ specifier }) => workspaceTarget(specifier, manifest, names) ?? []),
  );
  const declared = [...manifest.runtime, ...manifest.dev].filter((name) => names.includes(name));
  for (const name of imported)
    if (!declared.includes(name))
      failures.push(`package.json: the root's tests and tools import ${name}, which devDependencies do not declare`);
  for (const name of declared) if (!imported.has(name)) failures.push(`package.json: declares unused workspace devDependency ${name}`);
  return failures;
}

/**
 * Relative imports of package source files from the root's tests, as "file: specifier" lines. Tests reach a package
 * through its entries, as hosts and extensions do; an internal entry such as @ptica/core/engine serves a test that needs
 * more. Code that a test bundles or runs from the root ("./packages/<name>/src/...") counts too. `allowed` maps the
 * source files that tests may still import to the reason; one that no test imports any more is reported as well.
 */
export function testSourceImports(root: string, allowed: Readonly<Record<string, string>>): string[] {
  const found: string[] = [];
  const imported = new Set<string>();
  for (const file of globSync("tests/**/*.{ts,mts}", { cwd: root })
    .map((path) => path.replaceAll("\\", "/"))
    .sort())
    for (const { specifier } of parseImports(readFileSync(resolve(root, file), "utf8"))) {
      const source = /^(?:\.\.?\/)+(packages\/[^/]+\/src\/.+)$/.exec(specifier)?.[1];
      if (!source) continue;
      imported.add(source);
      if (!(source in allowed)) found.push(`${file}: imports ${specifier} by relative path. Import the package entry instead.`);
    }
  for (const source of Object.keys(allowed)) if (!imported.has(source)) found.push(`${source}: no test imports it any more`);
  return found;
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
