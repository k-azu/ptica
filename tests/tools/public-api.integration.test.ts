import { execFileSync } from "node:child_process";
import { globSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { internalDeclarationReferences, MAIN_ENTRY_AUDIENCE, publicApi, SUBPATH_AUDIENCE, subpathEntries } from "../../tools/public-api.ts";

it("公開APIの一覧が記録と一致する（意図した変更なら pnpm gen-public-api で更新する）", () => {
  const api = publicApi();
  for (const entry of ["@ptica/core", "@ptica/core/engine"]) expect(api[entry]).toContain("scanSlideIssues");
  expect(api).toEqual(JSON.parse(readFileSync("tools/public-api.json", "utf8")));
}, 120_000);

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

it("公開する全てのサブパスに利用者を決めている", () => {
  const paths = subpathEntries().map(([path]) => path);
  expect(paths).toContain("@ptica/core/engine");
  expect(paths).toContain("@ptica/renderer/adapter");
  expect(paths.filter((path) => !(path in SUBPATH_AUDIENCE))).toEqual([]);
  expect(Object.keys(SUBPATH_AUDIENCE).filter((path) => !paths.includes(path))).toEqual([]);
  const api = publicApi();
  expect(Object.keys(MAIN_ENTRY_AUDIENCE).filter((name) => !(name in api))).toEqual([]);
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
  execFileSync("pnpm", ["exec", "tsc", "-b"], { stdio: "pipe" });
  expect(internalDeclarationReferences()).toEqual([]);
}, 180_000);
