// Inspect the file list selected by the same packer used to distribute the SDK.
import { execFileSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";

type Packed = { name: string; files: { path: string }[] };
const result: Packed | Packed[] = JSON.parse(
  execFileSync("pnpm", ["--filter", "./packages/**", "--recursive", "pack", "--dry-run", "--json"], {
    encoding: "utf8",
    maxBuffer: 8 * 1024 * 1024,
  }),
);
const packs = Array.isArray(result) ? result : [result];
const contents = new Map(packs.map((pack) => [pack.name, new Set(pack.files.map((file) => file.path))]));
function exportPaths(entry: unknown): string[] {
  if (typeof entry === "string") return [entry];
  return entry && typeof entry === "object" ? Object.values(entry).flatMap(exportPaths) : [];
}
for (const entry of readdirSync("packages", { withFileTypes: true })) {
  if (!entry.isDirectory()) continue;
  const directory = join("packages", entry.name);
  const manifest = JSON.parse(readFileSync(join(directory, "package.json"), "utf8"));
  const files = contents.get(manifest.name);
  if (!files?.has("LICENSE")) throw new Error(`${manifest.name}: missing package LICENSE`);
  for (const path of exportPaths(manifest.publishConfig?.exports ?? manifest.exports)) {
    if (!files.has(path.replace(/^\.\//, ""))) throw new Error(`${manifest.name}: missing export ${path}`);
  }
  for (const path of files) {
    if (/(?:\.test\.(?:ts|js)(?:\.map)?$|\.tsbuildinfo$)/u.test(path)) throw new Error(`${manifest.name}: unexpected file ${path}`);
    const output = /^dist\/(.+?)(?:\.d\.ts|\.js)(?:\.map)?$/u.exec(path);
    if (output && ![".ts", ".tsx", ".js", ".d.ts"].some((ext) => existsSync(join(directory, "src", output[1] + ext)))) {
      throw new Error(`${manifest.name}: stale compiler output ${path}. Remove the package's dist directory and rebuild.`);
    }
  }
}
console.log(`Verified the contents of ${packs.length} package tarballs.`);
