import { execFileSync } from "node:child_process";
import { globSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import {
  classMemberNames,
  collectEntrySignatures,
  internalDeclarationReferences,
  MAIN_ENTRY_AUDIENCE,
  NO_PUBLIC_API,
  parseDeclarationFile,
  publicApi,
  publicApiSignatures,
  SUBPATH_AUDIENCE,
  signatureEntries,
  subpaths,
} from "../../tools/public-api.ts";

let built = false;
function ensureDeclarations(): void {
  if (built) return;
  execFileSync("pnpm", ["exec", "tsc", "-b"], { stdio: "pipe" });
  built = true;
}

it("matches the recorded public API names (run pnpm gen-public-api after an intended API change)", () => {
  ensureDeclarations();
  const api = publicApi();
  for (const entry of ["@ptica/core", "@ptica/core/engine"]) expect(api[entry]).toContain("scanSlideIssues");
  expect(api).toEqual(JSON.parse(readFileSync("tools/public-api.json", "utf8")));
}, 180_000);

it("matches the recorded declaration-level public API signatures (run pnpm gen-public-api on intended API changes)", () => {
  ensureDeclarations();
  const signatures = publicApiSignatures();
  expect(signatures).toEqual(JSON.parse(readFileSync("tools/public-api-signatures.json", "utf8")));
  // Each exported name of an entry has one signature, so a name the parser cannot follow shows up here.
  const api = publicApi();
  for (const entry of signatureEntries()) expect(signatures[entry]?.length, entry).toBe(api[entry]?.length);
}, 180_000);

it("follows export lists, imports and re-exports to the declarations, and joins declarations that share a name", () => {
  const dir = mkdtempSync(join(tmpdir(), "public-api-"));
  try {
    writeFileSync(
      join(dir, "shapes.d.ts"),
      [
        "type Group = { children: Group[] };",
        "export declare function measure(value: string): number;",
        "export declare function measure(value: number): number;",
        "export declare const Box: { width: number };",
        "export type Box = { width: number };",
        "export type { Group as GroupElement };",
      ].join("\n"),
    );
    writeFileSync(
      join(dir, "index.d.ts"),
      [
        'import { Box } from "./shapes.ts";',
        "export { Box as Frame };",
        'export * from "./shapes.ts";',
        'export { Type } from "typebox";',
      ].join("\n"),
    );
    expect(collectEntrySignatures(join(dir, "index.d.ts"))).toEqual(
      new Map([
        ["Frame", "export declare const Frame: { width: number } export type Frame = { width: number }"],
        ["Type", 'export { Type } from "typebox"'],
        ["measure", "export declare function measure(value: string): number export declare function measure(value: number): number"],
        ["Box", "export declare const Box: { width: number } export type Box = { width: number }"],
        ["GroupElement", "export type GroupElement = { children: Group[] }"],
      ]),
    );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

it("extracts public and protected class member signatures while excluding private members", () => {
  const sample = `
export declare class Sample<T extends { id: string }> extends Base<{ size: number }> {
    #private;
    readonly id: string;
    private hidden(): void;
    protected internal(): number;
    protected static readonly shared: number;
    /* multi-line comment */
    constructor(id: string, options?: { flag?: boolean });
    /** JSDoc */
    run(value: string): Promise<boolean>;
    get active(): boolean;
    huge(deck?: { ${"slide: string; ".repeat(200)} }): void;
}
declare class Hidden {
    shown(): void;
}
export { Hidden as Renamed };
`;
  const file = parseDeclarationFile(sample);
  expect(file.declarations.get("Sample")).toBe("export declare class Sample<T extends { id: string }> extends Base< { size: number }>");
  const sigs = file.members.get("Sample")!;
  expect(sigs).toEqual([
    "constructor(id: string, options?: { flag?: boolean })",
    "get active(): boolean",
    expect.stringMatching(/^huge: declaration of \d+ characters [0-9a-f]{12}$/),
    "protected internal(): number",
    "protected static readonly shared: number",
    "readonly id: string",
    "run(value: string): Promise<boolean>",
  ]);
  expect(classMemberNames(sigs)).toEqual(["active", "huge", "id", "protected internal", "protected shared", "run"]);
  expect(file.members.get("Hidden")).toEqual(["shown(): void"]);
});

it("records the members of every class that an app or extension entry exports, under the entry that exports it", () => {
  ensureDeclarations();
  const api = publicApi();
  // @ptica/core and the Office model export different classes named Editor, and each subclass records its own members.
  expect(api["@ptica/core#Editor"]).toEqual(expect.arrayContaining(["command", "deck", "propose"]));
  expect(api["@ptica/core/app-api#Editor"]).toEqual(expect.arrayContaining(["accept", "transact", "undo"]));
  expect(api["@ptica/extension-office/app-api#Editor"]).toContain("drawingCapabilities");
  const classes = Object.keys(api).filter((key) => key.includes("#"));
  const signatures = publicApiSignatures();
  for (const entry of signatureEntries())
    for (const signature of signatures[entry]!) {
      const name = /^export (?:declare )?(?:abstract )?class (\w+)/.exec(signature)?.[1];
      if (name) expect(classes, signature).toContain(`${entry}#${name}`);
    }
}, 180_000);

it("基本のCanvasとSDKを組み込むアプリの実行時依存が標準UIやOffice拡張を要求しない", () => {
  const packages = new Set(["canvas", "sdk"]);
  for (const name of packages) {
    const manifest = JSON.parse(readFileSync(`packages/${name}/package.json`, "utf8"));
    for (const dependency of Object.keys({ ...manifest.dependencies, ...manifest.optionalDependencies, ...manifest.peerDependencies })) {
      if (dependency.startsWith("@ptica/")) packages.add(dependency.slice("@ptica/".length));
    }
  }
  expect([...packages].filter((name) => name === "editor-ui" || name.startsWith("extension-"))).toEqual([]);
});

it("chooses the audience of every subpath, code, JSON Schema and style sheet alike", () => {
  const paths = subpaths().map(([path]) => path);
  expect(paths).toEqual(expect.arrayContaining(["@ptica/core/engine", "@ptica/renderer/adapter", "@ptica/editor-ui/style.css"]));
  expect(paths.filter((path) => path.endsWith(".schema.json")).length).toBeGreaterThan(0);
  expect(paths.filter((path) => !(path in SUBPATH_AUDIENCE))).toEqual([]);
  expect(Object.keys(SUBPATH_AUDIENCE).filter((path) => !paths.includes(path))).toEqual([]);
  const api = publicApi();
  expect(Object.keys(MAIN_ENTRY_AUDIENCE).filter((name) => !(name in api))).toEqual([]);
});

it("records the entries of every package under packages/", () => {
  const recorded = Object.keys(JSON.parse(readFileSync("tools/public-api.json", "utf8")));
  for (const file of globSync("packages/*/package.json")) {
    const manifest = JSON.parse(readFileSync(file, "utf8"));
    const dir = file.split(/[\\/]/)[1]!;
    if (NO_PUBLIC_API.includes(dir)) expect(manifest.publishConfig, dir).toBeUndefined();
    else expect(recorded, dir).toContain(manifest.name);
  }
  expect(NO_PUBLIC_API.filter((dir) => !globSync(`packages/${dir}/package.json`).length)).toEqual([]);
});

it("offers the same application API through @ptica/core and the Office model, and more to extensions", () => {
  const api = publicApi();
  const core = api["@ptica/core"]!;
  const office = api["@ptica/extension-office/model"]!;
  const officeEdits = office.filter((name) => !core.includes(name));
  expect(core.filter((name) => !office.includes(name))).toEqual([]);
  expect(officeEdits).toContain("setShapeAdjustments");
  expect(officeEdits.filter((name) => !api["@ptica/extension-office/app-api"]!.includes(name))).toEqual([]);
  // Applications create, read, check and edit documents. Extension points, low-level helpers and the types of
  // individual operations are for extensions, and rebasing proposals stays inside the editor.
  expect(core).toEqual(expect.arrayContaining(["Editor", "Operation", "insertText", "validateDeck", "Rect"]));
  for (const name of ["ExtensionRegistry", "EditorDrawing", "locateElement", "checkFonts", "resolveColor", "InsertElement", "rebase"])
    expect(core, name).not.toContain(name);
  expect(api["@ptica/core/operations"]).toContain("InsertElement");
  const extension = api["@ptica/core/app-api"]!;
  expect(core.filter((name) => !extension.includes(name))).toEqual([]);
  expect(extension).toEqual(expect.arrayContaining(["ExtensionRegistry", "locateElement", "checkFonts", "resolveColor"]));
  for (const name of ["snapMove", "rebase", "InsertElement"]) expect(extension, name).not.toContain(name);
}, 120_000);

it("publishes every entry point that a package exports from its source", () => {
  for (const dir of globSync("packages/*/package.json")) {
    const manifest = JSON.parse(readFileSync(dir, "utf8"));
    if (!manifest.publishConfig?.exports) continue;
    expect(Object.keys(manifest.publishConfig.exports).sort(), manifest.name).toEqual(Object.keys(manifest.exports).sort());
  }
});

// It builds the declarations first. After the typecheck step of pnpm check they are up to date and the build takes under a
// second, but in a fresh worktree it takes about 20 seconds, so give it room.
it("keeps internal entry points out of the declarations of app and extension entries", () => {
  ensureDeclarations();
  expect(internalDeclarationReferences()).toEqual([]);
}, 180_000);
