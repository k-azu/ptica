// Bundle the reference extension, webview and MCP server with their assets and third-party notices.
// Run `pnpm vscode:build` to write the bundles to `apps/vscode/dist/`.

import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { build } from "esbuild";

mkdirSync("apps/vscode/dist", { recursive: true });
mkdirSync("out", { recursive: true });
const inputs = new Set<string>();
async function bundle(options: Parameters<typeof build>[0]) {
  const result = await build({ ...options, metafile: true });
  for (const path of Object.keys(result.metafile!.inputs)) inputs.add(path);
}
await bundle({
  entryPoints: ["apps/vscode/src/extension.ts"],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "cjs",
  external: ["vscode"],
  outfile: "apps/vscode/dist/extension.cjs",
});
await bundle({
  entryPoints: ["apps/vscode/src/webview.ts"],
  bundle: true,
  platform: "browser",
  minify: true,
  target: "es2023",
  format: "iife",
  outfile: "apps/vscode/dist/webview.js",
});
await bundle({
  entryPoints: ["apps/vscode/src/mcp.ts"],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "cjs",
  outfile: "apps/vscode/dist/mcp.cjs",
});
copyFileSync("LICENSE", "apps/vscode/LICENSE");
copyFileSync("skills/ptica/SKILL.md", "apps/vscode/dist/SKILL.md");
writeFileSync(
  "apps/vscode/dist/editor.css",
  ["packages/canvas/canvas.css", "packages/editor-ui/style.css"].map((sheet) => readFileSync(sheet, "utf8")).join("\n"),
);
const packages = new Map<string, string>();
for (const input of inputs) {
  if (!input.includes("node_modules/")) continue;
  let directory = dirname(resolve(input));
  while (directory !== dirname(directory)) {
    const path = join(directory, "package.json");
    if (existsSync(path)) {
      const pkg = JSON.parse(readFileSync(path, "utf8"));
      if (pkg.name) {
        packages.set(`${pkg.name}@${pkg.version}`, directory);
        break;
      }
    }
    directory = dirname(directory);
  }
}
const notices = [
  "Licenses of third-party libraries and data bundled with Ptica\n",
  "--- Apache POI 5.4.1 preset shape definitions ---",
  ...["README.md", "poi-LICENSE.txt", "poi-NOTICE.txt"].map((name) => readFileSync(`packages/drawingml/third-party/${name}`, "utf8")),
];
for (const [name, directory] of [...packages].sort(([a], [b]) => a.localeCompare(b))) {
  const files = readdirSync(directory).filter((name) => /^(licen[cs]e|copying|notice)([.-]|$)/i.test(name));
  // npm配布物に欠けている同バージョンの原文: https://github.com/lddubeau/saxes/blob/v6.0.0/LICENSE
  if (!files.length && name === "saxes@6.0.0") {
    notices.push(`\n--- ${name} ---\n`, readFileSync("tools/licenses/saxes-6.0.0.txt", "utf8"));
    continue;
  }
  if (!files.length) throw new Error(`License file missing: ${name}`);
  notices.push(`\n--- ${name} ---\n`, ...files.map((file) => readFileSync(join(directory, file), "utf8")));
}
writeFileSync("apps/vscode/dist/THIRD_PARTY_NOTICES.txt", notices.join("\n"));
console.log("Built the VS Code extension in apps/vscode/dist.");

await bundle({
  entryPoints: ["apps/vscode/test/suite.ts"],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "cjs",
  external: ["vscode", "playwright"],
  outfile: "apps/vscode/dist/test.cjs",
});
