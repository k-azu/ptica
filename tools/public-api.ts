// Record package entry points, exports, and declaration-level public API signatures, class members included, for review.
// Run `pnpm gen-public-api` after an intended API change and review tools/public-api.json and tools/public-api-signatures.json.

import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, posix } from "node:path";
import { parseImports } from "./dependency-policy.ts";

/**
 * Workspace packages that publish no entry points of their own. @ptica/vega-runtime stands in for Vega-Lite's vega peer
 * through the pnpm override and re-exports Vega's own types.
 */
export const NO_PUBLIC_API = ["vega-runtime"];
/** The directory names under packages/ whose entries are classified and recorded: every package but NO_PUBLIC_API. */
function apiPackages(): string[] {
  return readdirSync("packages", { withFileTypes: true })
    .filter((entry) => entry.isDirectory() && existsSync(`packages/${entry.name}/package.json`) && !NO_PUBLIC_API.includes(entry.name))
    .map((entry) => entry.name)
    .sort();
}
/**
 * Who each subpath is for: code entries, JSON Schemas and style sheets alike. tools/public-api.json records the names of
 * every code entry.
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
  "@ptica/core/drawing": "extension",
  "@ptica/core/engine": "internal",
  "@ptica/core/operations": "extension",
  "@ptica/core/schema": "extension",
  "@ptica/core/validation": "extension",
  // The JSON Schemas of the stored document and template set at the current version, which their $id names.
  "@ptica/core/schema/deck.schema.json": "app",
  "@ptica/core/schema/template-set.schema.json": "app",
  "@ptica/canvas/canvas.css": "app",
  "@ptica/editor-ui/frame": "app",
  "@ptica/editor-ui/style.css": "app",
  "@ptica/document/engine": "internal",
  "@ptica/drawingml/chart": "extension",
  "@ptica/drawingml/diagram": "extension",
  "@ptica/drawingml/geometry": "extension",
  "@ptica/drawingml/geometry-schema": "extension",
  "@ptica/drawingml/paint": "extension",
  "@ptica/ooxml/adapter": "extension",
  "@ptica/ooxml/chart": "extension",
  "@ptica/ooxml/engine": "internal",
  "@ptica/renderer/adapter": "extension",
  "@ptica/renderer/engine": "internal",
  "@ptica/sdk/render": "app",
  "@ptica/extension-office/app-api": "extension",
  "@ptica/extension-office/model": "app",
  "@ptica/extension-office/renderer": "app",
  "@ptica/extension-office/ui": "app",
  // The JSON Schemas of the Office document and template set, which @ptica/extension-office/model types, at the current
  // version.
  "@ptica/extension-office/schema/deck.schema.json": "app",
  "@ptica/extension-office/schema/template-set.schema.json": "app",
  "@ptica/extension-chart/renderer": "app",
  "@ptica/extension-chart/ui": "app",
  "@ptica/extension-smartart/ui": "app",
  "@ptica/extension-bar-chart/renderer": "app",
  "@ptica/extension-bar-chart/ui": "app",
  "@ptica/extension-vega-lite/renderer": "app",
  "@ptica/extension-vega-lite/ui": "app",
  "@ptica/example-kpi/renderer": "app",
  "@ptica/example-kpi/ui": "app",
  "@ptica/example-text-card/renderer": "app",
  "@ptica/example-text-card/ui": "app",
};

/**
 * Who a package's main entry is for, when it is not for applications. The audiences mean the same as above.
 * @ptica/zip holds the ZIP checks that @ptica/document and @ptica/ooxml share. @ptica/interaction and @ptica/text-editor
 * are the drag and text input parts of @ptica/canvas.
 */
export const MAIN_ENTRY_AUDIENCE: Record<string, Audience> = {
  "@ptica/interaction": "internal",
  "@ptica/text-editor": "internal",
  "@ptica/zip": "internal",
};

/** The internal entry points: subpaths and main entries. */
export function internalEntries(): string[] {
  return Object.entries({ ...SUBPATH_AUDIENCE, ...MAIN_ENTRY_AUDIENCE }).flatMap(([path, audience]) =>
    audience === "internal" ? [path] : [],
  );
}

/** Every subpath of each package's exports ("." excluded) with its file: code, JSON Schemas and style sheets alike. */
export function subpaths(): [string, string][] {
  return apiPackages().flatMap((name) => {
    const dir = `packages/${name}`;
    const exports = JSON.parse(readFileSync(`${dir}/package.json`, "utf8")).exports as Record<string, unknown>;
    return Object.entries(exports)
      .filter(([path, file]) => path !== "." && typeof file === "string")
      .map(([path, file]): [string, string] => [`@ptica/${name}/${path.slice(2)}`, join(dir, file as string)]);
  });
}

/** The code subpath entries, whose names and signatures the snapshots record. */
const subpathEntries = (): [string, string][] => subpaths().filter(([, file]) => file.endsWith(".ts"));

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
    for (const { specifier } of parseImports(readFileSync(file, "utf8"))) {
      // Declarations keep the extension of the source import (.ts or .js) for a relative path.
      if (specifier.startsWith(".")) visit(posix.join(posix.dirname(file), specifier.replace(/(?<!\.d)\.(?:ts|js)$/, ".d.ts")));
      else if (internal.has(specifier)) found.add(`${file}: ${specifier}`);
    }
  };
  for (const name of apiPackages()) {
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

/**
 * The entries whose declarations tools/public-api-signatures.json records: every main entry and subpath for applications
 * and extensions, whose compatibility is promised. Internal entries may change in any release.
 */
export function signatureEntries(): string[] {
  const audiences: Record<string, Audience> = { ...SUBPATH_AUDIENCE, ...MAIN_ENTRY_AUDIENCE };
  const entries = [...apiPackages().map((name) => `@ptica/${name}`), ...subpathEntries().map(([path]) => path)];
  return entries.filter((entry) => (audiences[entry] ?? "app") !== "internal");
}

/** Strip JS/TS comments while preserving quoted string literals. */
export function stripDeclarationComments(source: string): string {
  let out = "";
  let i = 0;
  let quote: string | null = null;
  while (i < source.length) {
    const ch = source[i]!;
    const next = source[i + 1];
    if (quote) {
      out += ch;
      if (ch === "\\" && i + 1 < source.length) {
        out += next!;
        i += 2;
        continue;
      }
      if (ch === quote) quote = null;
      i++;
      continue;
    }
    if (ch === '"' || ch === "'" || ch === "`") {
      quote = ch;
      out += ch;
      i++;
      continue;
    }
    if (ch === "/" && next === "/") {
      i += 2;
      while (i < source.length && source[i] !== "\n") i++;
      continue;
    }
    if (ch === "/" && next === "*") {
      i += 2;
      while (i < source.length && !(source[i] === "*" && source[i + 1] === "/")) i++;
      i += 2;
      out += " ";
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

const collapseWhitespace = (text: string): string =>
  text
    .replace(/\s+/g, " ")
    .replace(/\s*([(),:;{}[\]])\s*/g, (_m, ch: string) => {
      if (ch === "," || ch === ";" || ch === ":") return `${ch} `;
      if (ch === "{") return " { ";
      if (ch === "}") return " }";
      return ch;
    })
    .replace(/\{\s+\}/g, "{}")
    .replace(/\(\s+/g, "(")
    .replace(/\s+\)/g, ")")
    .replace(/\[\s+/g, "[")
    .replace(/\s+\]/g, "]")
    .replace(/\s+;/g, ";")
    .replace(/;\s*}/g, " }")
    .replace(/\s+/g, " ")
    .trim();

/** Split a block of TypeScript declaration statements on top-level semicolons/closing braces. */
function splitDeclarationStatements(body: string): string[] {
  const statements: string[] = [];
  let start = 0;
  let brace = 0;
  let paren = 0;
  let bracket = 0;
  let quote: string | null = null;
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!;
    if (quote) {
      if (ch === "\\") i++;
      else if (ch === quote) quote = null;
      continue;
    }
    if (ch === '"' || ch === "'" || ch === "`") {
      quote = ch;
      continue;
    }
    if (ch === "{") brace++;
    else if (ch === "}") brace--;
    else if (ch === "(") paren++;
    else if (ch === ")") paren--;
    else if (ch === "[") bracket++;
    else if (ch === "]") bracket--;
    else if (ch === ";" && brace === 0 && paren === 0 && bracket === 0) {
      const piece = body.slice(start, i).trim();
      if (piece) statements.push(piece);
      start = i + 1;
    }
  }
  const rest = body.slice(start).trim();
  if (rest) statements.push(rest);
  return statements;
}

/**
 * A class declaration split into its header and its normalized public and protected member signatures, constructor
 * included. Subclasses can use protected members, so they are part of the API too. The body is the last top-level block,
 * so a header such as `class Box<T extends { id: string }>` stays whole.
 */
function splitClass(statement: string): { header: string; members: string[] } {
  let open = -1;
  let depth = 0;
  let quote: string | null = null;
  for (let i = 0; i < statement.length; i++) {
    const ch = statement[i]!;
    if (quote) {
      if (ch === "\\") i++;
      else if (ch === quote) quote = null;
      continue;
    }
    if (ch === '"' || ch === "'" || ch === "`") quote = ch;
    else if (ch === "{" && depth++ === 0) open = i;
    else if (ch === "}") depth--;
  }
  const members = splitDeclarationStatements(statement.slice(open + 1, statement.lastIndexOf("}")))
    .map(collapseWhitespace)
    .filter((member) => member.length > 0 && !member.startsWith("#") && !/^private\b/.test(member))
    .map(shortenMember)
    .sort();
  return { header: statement.slice(0, open).trim(), members };
}

// A member whose type the compiler spells out, such as a parameter whose default value gives its type, can take hundreds
// of kilobytes. Keep a hash of it, which still changes with the type.
const LONGEST_MEMBER = 2_000;
function shortenMember(member: string): string {
  if (member.length <= LONGEST_MEMBER) return member;
  const name = /^[^(<:]*/.exec(member)![0].trim();
  return `${name}: declaration of ${member.length} characters ${createHash("sha256").update(member).digest("hex").slice(0, 12)}`;
}

/** Extract member names (excluding constructor) from class member signatures, with "protected " before a protected one. */
export function classMemberNames(signatures: readonly string[]): string[] {
  const names: string[] = [];
  for (const sig of signatures) {
    const match = /^(protected\s+)?(?:(?:static|abstract|readonly|override|get|set|public)\s+)*([A-Za-z_$]\w*)\s*[?(<!:=]/.exec(sig);
    const name = match?.[2];
    if (name && name !== "constructor") names.push(match?.[1] ? `protected ${name}` : name);
  }
  return unique(names);
}

/** Resolve a declaration file path from a package specifier or relative declaration path. */
function resolveDtsImport(fromFile: string, specifier: string): string | undefined {
  if (specifier.startsWith(".")) {
    const candidate = posix.join(posix.dirname(fromFile), specifier.replace(/(?<!\.d)\.(?:ts|js)$/, ".d.ts"));
    return existsSync(candidate) ? candidate : undefined;
  }
  if (specifier.startsWith("@ptica/")) {
    const [, pkgName, ...subpath] = specifier.split("/");
    const dir = `packages/${pkgName}`;
    const manifestPath = `${dir}/package.json`;
    if (!existsSync(manifestPath)) return undefined;
    const manifest = JSON.parse(readFileSync(manifestPath, "utf8"));
    const key = subpath.length ? `./${subpath.join("/")}` : ".";
    const target = manifest.publishConfig?.exports?.[key] as { types?: string } | undefined;
    if (target?.types) {
      const candidate = posix.join(dir, target.types);
      return existsSync(candidate) ? candidate : undefined;
    }
  }
  return undefined;
}

/** The top-level statements of a declaration file without comments, each on one line. */
function topLevelStatements(clean: string): string[] {
  const statements: string[] = [];
  let i = 0;
  while (i < clean.length) {
    while (i < clean.length && /\s/.test(clean[i]!)) i++;
    if (i >= clean.length) break;
    const start = i;
    let brace = 0;
    let paren = 0;
    let bracket = 0;
    let angle = 0;
    let quote: string | null = null;
    // Whether the block that is open at the top level can be a body: one inside type parameters, such as the constraint
    // of class Box<T extends { id: string }>, cannot.
    let body = false;
    while (i < clean.length) {
      const ch = clean[i]!;
      if (quote) {
        if (ch === "\\") i++;
        else if (ch === quote) quote = null;
        i++;
        continue;
      }
      if (ch === '"' || ch === "'" || ch === "`") {
        quote = ch;
        i++;
        continue;
      }
      if (ch === "{") {
        if (brace++ === 0) body = angle === 0 && paren === 0 && bracket === 0;
      } else if (ch === "<") angle++;
      else if (ch === ">" && clean[i - 1] !== "=" && angle > 0) angle--;
      else if (ch === "}") {
        brace--;
        if (brace === 0 && paren === 0 && bracket === 0 && body) {
          const prefix = clean.slice(start, i + 1).trimStart();
          if (/^(?:export\s+)?(?:declare\s+)?(?:abstract\s+)?(?:class|interface|enum|namespace|module|global)\b/.test(prefix)) {
            i++;
            break;
          }
        }
      } else if (ch === "(") paren++;
      else if (ch === ")") paren--;
      else if (ch === "[") bracket++;
      else if (ch === "]") bracket--;
      else if (ch === ";" && brace === 0 && paren === 0 && bracket === 0) {
        i++;
        break;
      }
      i++;
    }
    const statement = collapseWhitespace(clean.slice(start, i).replace(/;\s*$/, ""));
    if (statement) statements.push(statement);
  }
  return statements;
}

/** What a declaration file declares, imports and exports. */
export interface DeclarationFile {
  /** Every top-level declaration by name, exported or not. Overloads and declarations that share a name are joined. */
  declarations: Map<string, string>;
  /** The public and protected member signatures of each class among the declarations, by name. */
  members: Map<string, string[]>;
  /** Names declared with export. */
  exported: Set<string>;
  /** Imported names, by local name. */
  imports: Map<string, { specifier: string; name: string }>;
  /** Names exported by a list without from (`export { a as b }`), with the local name each exports. */
  exportLists: Map<string, string>;
  /** Names exported from another module (`export { a as b } from "x"`). */
  reExports: Map<string, { specifier: string; name: string }>;
  /** Modules re-exported with `export *`. */
  stars: string[];
}

const DECLARATION = /^(export\s+)?(?:declare\s+)?(?:abstract\s+)?(?:function|const|let|var|class|interface|type|enum)\s+([A-Za-z_$]\w*)/;

export function parseDeclarationFile(dtsSource: string): DeclarationFile {
  const file: DeclarationFile = {
    declarations: new Map(),
    members: new Map(),
    exported: new Set(),
    imports: new Map(),
    exportLists: new Map(),
    reExports: new Map(),
    stars: [],
  };
  for (const statement of topLevelStatements(stripDeclarationComments(dtsSource))) {
    const list = /^(import|export)\s+(?:type\s+)?\{([^}]*)\}(?:\s*from\s+["']([^"']+)["'])?$/.exec(statement);
    if (list) {
      const [, kind, items, specifier] = list;
      for (const item of items!.split(",")) {
        const [local, alias] = item
          .trim()
          .replace(/^type\s+/, "")
          .split(/\s+as\s+/) as [string, string?];
        if (!local) continue;
        const name = alias ?? local;
        if (kind === "import") {
          if (specifier) file.imports.set(name, { specifier, name: local });
        } else if (specifier) file.reExports.set(name, { specifier, name: local });
        else file.exportLists.set(name, local);
      }
      continue;
    }
    const star = /^export\s+\*\s+from\s+["']([^"']+)["']$/.exec(statement);
    if (star) {
      file.stars.push(star[1]!);
      continue;
    }
    const match = DECLARATION.exec(statement);
    if (!match) continue;
    const name = match[2]!;
    if (match[1]) file.exported.add(name);
    let text = match[1] ? statement : `export ${statement}`;
    // A class keeps its header here and its members apart, so that the snapshot lists each member on a line of its own.
    if (/^export\s+(?:declare\s+)?(?:abstract\s+)?class\b/.test(text)) {
      const { header, members } = splitClass(text);
      text = header;
      file.members.set(name, members);
    }
    // The declared type of a TypeBox schema spells out the whole schema: OPERATIONS alone takes 640 KB. Keep a hash of it,
    // which still changes with the schema.
    else if (text.length > 240 && /^export\s+declare\s+const\b/.test(text) && /\bType\.T\w+</.test(text))
      text = `export declare const ${name}: TypeBox schema ${createHash("sha256").update(text).digest("hex").slice(0, 12)}`;
    // Overloads, merged declarations and a value and type of the same name, such as a schema and its type, all count.
    file.declarations.set(name, file.declarations.has(name) ? `${file.declarations.get(name)} ${text}` : text);
  }
  return file;
}

const parsedDeclarations = new Map<string, DeclarationFile>();
function declarationFile(path: string): DeclarationFile {
  let file = parsedDeclarations.get(path);
  if (!file) {
    if (!existsSync(path)) throw new Error(`Missing declaration file ${path}. Run pnpm build.`);
    file = parseDeclarationFile(readFileSync(path, "utf8"));
    parsedDeclarations.set(path, file);
  }
  return file;
}

/** A signature under the name that an entry exports it as. */
function renamed(signature: string, from: string, to: string): string {
  if (from === to) return signature;
  return signature.replace(new RegExp(`(\\b(?:function|const|let|var|class|interface|type|enum)\\s+)${from}\\b`, "g"), `$1${to}`);
}

/** The signature of a name that a module outside the workspace exports, which the snapshot does not follow. */
const external = (specifier: string, from: string, to: string) =>
  `export { ${from === to ? from : `${from} as ${to}`} } from "${specifier}"`;

/** The declarations of an exported name, and the members of the class among them. */
interface Exported {
  signature: string;
  members?: string[] | undefined;
}
const exportedAs = (found: Exported, from: string, to: string): Exported => ({ ...found, signature: renamed(found.signature, from, to) });

/** The declarations of a name as a declaration file exports it, following export lists, imports and re-exports. */
function exportedDeclaration(path: string, name: string, seen = new Set<string>()): Exported | undefined {
  const key = `${path}#${name}`;
  if (seen.has(key)) return undefined;
  seen.add(key);
  const file = declarationFile(path);
  const declared = (local: string): Exported | undefined => {
    const signature = file.declarations.get(local);
    return signature === undefined ? undefined : { signature, members: file.members.get(local) };
  };
  if (file.exported.has(name)) return declared(name);
  const local = file.exportLists.get(name);
  if (local !== undefined) {
    const own = declared(local);
    if (own) return exportedAs(own, local, name);
    const imported = file.imports.get(local);
    if (!imported) return undefined;
    const target = resolveDtsImport(path, imported.specifier);
    if (!target) return { signature: external(imported.specifier, imported.name, name) };
    const found = exportedDeclaration(target, imported.name, seen);
    return found && exportedAs(found, imported.name, name);
  }
  const reExport = file.reExports.get(name);
  if (reExport) {
    const target = resolveDtsImport(path, reExport.specifier);
    if (!target) return { signature: external(reExport.specifier, reExport.name, name) };
    const found = exportedDeclaration(target, reExport.name, seen);
    return found && exportedAs(found, reExport.name, name);
  }
  for (const specifier of file.stars) {
    const target = resolveDtsImport(path, specifier);
    const found = target && exportedDeclaration(target, name, seen);
    if (found) return found;
  }
  return undefined;
}

function exportedNames(path: string, seen = new Set<string>()): Set<string> {
  if (seen.has(path)) return new Set();
  seen.add(path);
  const file = declarationFile(path);
  const names = new Set([...file.exported, ...file.exportLists.keys(), ...file.reExports.keys()]);
  for (const specifier of file.stars) {
    const target = resolveDtsImport(path, specifier);
    if (target) for (const name of exportedNames(target, seen)) names.add(name);
  }
  return names;
}

/** The declarations of each name that a declaration entry exports. A name that cannot be resolved has none. */
function entryDeclarations(dtsFile: string): Map<string, Exported> {
  const result = new Map<string, Exported>();
  for (const name of exportedNames(dtsFile)) {
    const found = exportedDeclaration(dtsFile, name);
    if (found) result.set(name, found);
  }
  return result;
}

/** The signature of each name that a declaration entry exports. A name that cannot be resolved has none. */
export function collectEntrySignatures(dtsFile: string): Map<string, string> {
  return new Map([...entryDeclarations(dtsFile)].map(([name, { signature }]) => [name, signature]));
}

/**
 * The member signatures of every class that an app or extension entry exports, by "<entry>#<class>". Two entries can
 * export different classes under one name, as @ptica/core and @ptica/extension-office/model both export Editor.
 */
function classMembers(): Map<string, string[]> {
  const result = new Map<string, string[]>();
  for (const entry of signatureEntries())
    for (const [name, { members }] of [...entryDeclarations(dtsEntryFor(entry))].sort(([a], [b]) => a.localeCompare(b)))
      if (members) result.set(`${entry}#${name}`, members);
  return result;
}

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
      const entry = JSON.parse(readFileSync(join(dir, "package.json"), "utf8")).exports[subpath.length ? `./${subpath.join("/")}` : "."];
      if (typeof entry === "string") names.push(...exportsOf(join(dir, entry), seen));
    }
  }
  return names;
}

const unique = (names: string[]) => [...new Set(names)].sort();

function dtsEntryFor(entrySpecifier: string): string {
  const [, pkgName, ...subpath] = entrySpecifier.split("/");
  const dir = `packages/${pkgName}`;
  const manifest = JSON.parse(readFileSync(`${dir}/package.json`, "utf8"));
  const key = subpath.length ? `./${subpath.join("/")}` : ".";
  const types = (manifest.publishConfig?.exports?.[key] as { types?: string } | undefined)?.types;
  if (!types) throw new Error(`Missing publishConfig.exports[${key}].types for ${entrySpecifier}`);
  return posix.join(dir, types);
}

export function publicApi(): Record<string, string[]> {
  const api: Record<string, string[]> = {};
  for (const name of apiPackages()) {
    const dir = `packages/${name}`;
    const entry = JSON.parse(readFileSync(`${dir}/package.json`, "utf8")).exports["."];
    api[`@ptica/${name}`] = unique(exportsOf(join(dir, typeof entry === "string" ? entry : "./src/index.ts")));
  }
  for (const [path, file] of subpathEntries()) api[path] = unique(exportsOf(file));
  for (const [key, members] of classMembers()) api[key] = classMemberNames(members);
  return api;
}

/** The declaration signatures of the app and extension entries, and the member signatures of the classes they export. */
export function publicApiSignatures(): Record<string, string[]> {
  const result: Record<string, string[]> = {};
  for (const entry of signatureEntries()) {
    const map = collectEntrySignatures(dtsEntryFor(entry));
    result[entry] = [...map.entries()].sort(([a], [b]) => a.localeCompare(b)).map(([, sig]) => sig);
  }
  for (const [key, members] of classMembers()) result[key] = members;
  return result;
}

if (process.argv[1]?.endsWith("public-api.ts")) {
  execFileSync("pnpm", ["exec", "tsc", "-b"], { stdio: "inherit" });
  writeFileSync("tools/public-api.json", `${JSON.stringify(publicApi(), null, 2)}\n`);
  writeFileSync("tools/public-api-signatures.json", `${JSON.stringify(publicApiSignatures(), null, 2)}\n`);
  execFileSync("pnpm", ["exec", "biome", "format", "--write", "tools/public-api.json", "tools/public-api-signatures.json"]);
  console.log("wrote tools/public-api.json and tools/public-api-signatures.json");
}
