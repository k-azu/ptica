// Find the exports of package source files that no other file imports, so that a name a module keeps for itself does
// not stay exported. The names of app and extension entries count as used: tools/public-api.json records them.
// The unused-exports integration test calls unusedExports() during `pnpm test`. Run `node tools/unused-exports.ts` to list them.

import { existsSync, globSync, readFileSync } from "node:fs";
import { posix, resolve } from "node:path";
import { type WorkspacePackage, workspacePackages } from "./dependency-policy.ts";
import { MAIN_ENTRY_AUDIENCE, NO_PUBLIC_API, SUBPATH_AUDIENCE } from "./public-api.ts";

/** What a module exports, as its top-level export statements say. */
export interface ModuleExports {
  /** Names the module declares with export, or exports from a list without from (`export { a as b }`). */
  own: Set<string>;
  /** Names exported from another module (`export { a as b } from "x"`), by exported name. `export * as ns` forwards "*". */
  forwarded: Map<string, { specifier: string; name: string }>;
  /** Modules re-exported with `export *`. */
  stars: string[];
}

/**
 * What a file imports from one module: some names, or every name when a namespace or a dynamic import leaves the file's
 * sight, such as `f(ns)`, `{ ...ns }` or `typeof ns`.
 */
export interface ModuleImport {
  specifier: string;
  names: string[] | "all";
}

// Biome formats every top-level statement from the first column, so the anchors skip nested declarations and examples
// in comments.
const DECLARATION =
  /^export\s+(?:declare\s+)?(?:async\s+)?(?:abstract\s+)?(?:function\s*\*?\s*|const\s+enum\s+|const\s+|let\s+|var\s+|class\s+|interface\s+|type\s+|enum\s+|namespace\s+)([A-Za-z_$][\w$]*)/gm;
const LIST = /^export\s+(?:type\s+)?\{([^}]*)\}(?:\s*from\s*["']([^"']+)["'])?/gm;
const STAR = /^export\s+\*\s+(?:as\s+([\w$]+)\s+)?from\s*["']([^"']+)["']/gm;
// Imports are read anywhere, as dependency-policy reads them: code that a test bundles from a string imports too.
const IMPORT = /(?:^|[^\w.$])import\s+(?:type\s+)?([\w*${}\s,]+?)\s*from\s*["']([^"']+)["']/g;
const DYNAMIC = /(?:^|[^\w.$])import\s*\(\s*["']([^"']+)["']\s*\)/g;

/** The names of a list such as `{ a, type b as c }`, as [local or imported name, exported or local name]. */
function listItems(list: string): [string, string][] {
  return list.split(",").flatMap((item) => {
    const [first, alias] = item
      .trim()
      .replace(/^type\s+/, "")
      .split(/\s+as\s+/);
    return first ? [[first, alias ?? first] as [string, string]] : [];
  });
}

export function parseExports(text: string): ModuleExports {
  const module: ModuleExports = { own: new Set(), forwarded: new Map(), stars: [] };
  for (const [, name] of text.matchAll(DECLARATION)) module.own.add(name!);
  for (const [, list, specifier] of text.matchAll(LIST))
    for (const [local, exported] of listItems(list!)) {
      if (specifier) module.forwarded.set(exported, { specifier, name: local });
      else module.own.add(exported);
    }
  for (const [, namespace, specifier] of text.matchAll(STAR))
    if (namespace) module.forwarded.set(namespace, { specifier: specifier!, name: "*" });
    else module.stars.push(specifier!);
  return module;
}

/**
 * The names that a file reads from a namespace object bound to `local`: each `local.name`, or every name when the file
 * uses the object itself. `skip` is the range of the declaration that binds it.
 */
function namespaceReads(text: string, local: string, skip: [number, number]): string[] | "all" {
  const names = new Set<string>();
  const escaped = local.replaceAll("$", "\\$");
  for (const match of text.matchAll(new RegExp(`(?<![\\w$.])${escaped}(?![\\w$])(?:\\s*\\.\\s*([A-Za-z_$][\\w$]*))?`, "g"))) {
    if (match.index >= skip[0] && match.index < skip[1]) continue;
    if (!match[1]) return "all";
    names.add(match[1]);
  }
  return [...names];
}

/** The names that a dynamic import at `index`, `length` characters long, takes from its module. */
function dynamicReads(text: string, index: number, length: number): string[] | "all" {
  const before = text.slice(0, index);
  const after = text.slice(index + length);
  // const { a, b: c } = await import("x")
  const destructured = /(?:const|let|var)\s*\{([^{}]*)\}\s*=\s*(?:await\s+)?$/.exec(before);
  if (destructured) {
    const keys = destructured[1]!.split(",").map((item) => item.trim().split(/\s*[:=]\s*/)[0]!);
    return keys.some((key) => key.startsWith("...")) ? "all" : keys.filter(Boolean);
  }
  // const m = await import("x"), then m.a
  const bound = /(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=\s*(?:await\s+)?$/.exec(before);
  if (bound) return namespaceReads(text, bound[1]!, [bound.index, index + length]);
  // (await import("x")).a, or import("x").A in a type
  const member = /^\s*\)?\s*\.\s*([A-Za-z_$][\w$]*)/.exec(after);
  if (member) return [member[1]!];
  // await import("x"); for its effects alone
  if (/(?:^|[;{}])\s*await\s+$/.test(before) && /^\s*;/.test(after)) return [];
  return "all";
}

export function parseModuleImports(text: string): ModuleImport[] {
  const found: ModuleImport[] = [];
  for (const match of text.matchAll(IMPORT)) {
    const [statement, clause, specifier] = match;
    const braces = /\{([^}]*)\}/.exec(clause!);
    const names = braces ? listItems(braces[1]!).map(([imported]) => imported) : [];
    const rest = clause!.replace(/\{[^}]*\}/, "").trim();
    const namespace = /\*\s*as\s+([A-Za-z_$][\w$]*)/.exec(rest)?.[1];
    if (/^[A-Za-z_$][\w$]*/.test(rest) && !rest.startsWith("*")) names.push("default");
    const reads = namespace ? namespaceReads(text, namespace, [match.index, match.index + statement.length]) : [];
    found.push({ specifier: specifier!, names: reads === "all" ? "all" : [...names, ...reads] });
  }
  for (const match of text.matchAll(DYNAMIC)) {
    // The pattern may take the character before import.
    const start = match.index + match[0].indexOf("import");
    found.push({ specifier: match[1]!, names: dynamicReads(text, start, match.index + match[0].length - start) });
  }
  return found;
}

/** The file that a specifier imported by a file points to, relative to the root, or undefined outside the workspace. */
function resolveSpecifier(root: string, from: string, specifier: string, packages: WorkspacePackage[]): string | undefined {
  if (specifier.startsWith(".")) {
    const path = posix.normalize(posix.join(posix.dirname(from), specifier));
    return path.endsWith(".js") && !existsSync(resolve(root, path)) ? `${path.slice(0, -3)}.ts` : path;
  }
  const pkg = packages.find((other) => specifier === other.name || specifier.startsWith(`${other.name}/`));
  return pkg?.exports.get(`.${specifier.slice(pkg.name.length)}`);
}

/** The code entries of the packages whose names an application or an extension may import. */
function publicEntries(packages: WorkspacePackage[]): string[] {
  return packages.flatMap((pkg) => {
    if (!pkg.dir.startsWith("packages/") || NO_PUBLIC_API.includes(pkg.dir.slice("packages/".length))) return [];
    return [...pkg.exports].flatMap(([path, file]) => {
      const audience = path === "." ? (MAIN_ENTRY_AUDIENCE[pkg.name] ?? "app") : SUBPATH_AUDIENCE[`${pkg.name}${path.slice(1)}`];
      return file.endsWith(".ts") && audience !== "internal" ? [file] : [];
    });
  });
}

const USERS = ["packages/*/{src,examples,test}/**/*.ts", "apps/**/*.ts", "tests/**/*.ts", "tools/**/*.ts", "*.ts"];

/**
 * The exports of the non-test source files under packages/<name>/src that no other file imports, as "file: name" lines.
 * A name counts as used when a file imports it, reads it from a namespace or a dynamic import, or lets such a namespace
 * leave its sight, when a used re-export forwards it, or when an app or extension entry exports it. A module's own use of
 * a name does not count.
 */
export function unusedExports(root: string): string[] {
  const packages = workspacePackages(root);
  const files = globSync(USERS, { cwd: root })
    .map((file) => file.replaceAll("\\", "/"))
    .filter((file) => !/(?:^|\/)(?:node_modules|dist|out)\//.test(file) && !file.endsWith(".d.ts"))
    .sort();
  const candidates = files.filter((file) => /^packages\/[^/]+\/src\//.test(file) && !file.endsWith(".test.ts"));
  const texts = new Map(files.map((file) => [file, readFileSync(resolve(root, file), "utf8")]));
  const modules = new Map(candidates.map((file) => [file, parseExports(texts.get(file)!)]));
  const target = (from: string, specifier: string) => resolveSpecifier(root, from, specifier, packages);

  const used = new Set<string>();
  const seen = new Set<string>();
  const use = (file: string | undefined, name: string): void => {
    const module = file && modules.get(file);
    const key = `${file}: ${name}`;
    if (!module || seen.has(key)) return;
    seen.add(key);
    const forwarded = module.forwarded.get(name);
    if (module.own.has(name) || forwarded) used.add(key);
    if (forwarded?.name === "*") useAll(target(file, forwarded.specifier));
    else if (forwarded) use(target(file, forwarded.specifier), forwarded.name);
    else if (!module.own.has(name)) for (const star of module.stars) use(target(file, star), name);
  };
  const names = (file: string | undefined, visited = new Set<string>()): string[] => {
    const module = file && modules.get(file);
    if (!module || visited.has(file)) return [];
    visited.add(file);
    return [...module.own, ...module.forwarded.keys(), ...module.stars.flatMap((star) => names(target(file, star), visited))];
  };
  const useAll = (file: string | undefined) => {
    for (const name of names(file)) use(file, name);
  };

  for (const entry of publicEntries(packages)) useAll(entry);
  for (const file of files)
    for (const { specifier, names: imported } of parseModuleImports(texts.get(file)!)) {
      const resolved = target(file, specifier);
      if (resolved === file) continue;
      if (imported === "all") useAll(resolved);
      else for (const name of imported) use(resolved, name);
    }

  return [...modules].flatMap(([file, module]) =>
    [...module.own, ...module.forwarded.keys()].filter((name) => !used.has(`${file}: ${name}`)).map((name) => `${file}: ${name}`),
  );
}

if (import.meta.main) {
  const found = unusedExports(process.cwd());
  for (const line of found) console.log(line);
  console.error(`${found.length} unused exports`);
}
