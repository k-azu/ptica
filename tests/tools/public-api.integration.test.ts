import { execFileSync } from "node:child_process";
import { globSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";
import {
  INTERNAL_DECLARATION_EXCEPTIONS,
  internalDeclarationReferences,
  MAIN_ENTRY_AUDIENCE,
  publicApi,
  SUBPATH_AUDIENCE,
  subpathEntries,
} from "../../tools/public-api.ts";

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

it("offers the core's application API through @ptica/core and the Office model", () => {
  const api = publicApi();
  const shared = api["@ptica/core/app-api"]!;
  expect(shared).toContain("insertText");
  expect(shared).not.toContain("snapMove");
  for (const entry of ["@ptica/core", "@ptica/extension-office/model"])
    expect(
      shared.filter((name) => !api[entry]!.includes(name)),
      entry,
    ).toEqual([]);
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
  const allowed = Object.entries(INTERNAL_DECLARATION_EXCEPTIONS).flatMap(([name, files]) =>
    files.map((file) => `packages/${name}/dist/${file}.d.ts: @ptica/core/engine`),
  );
  const found = internalDeclarationReferences();
  expect(found.filter((line) => !allowed.includes(line))).toEqual([]);
  expect(allowed.filter((line) => !found.includes(line))).toEqual([]);
}, 180_000);
