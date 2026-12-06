// Check the exports, licenses and compiled files in package tarballs and test an installed SDK consumer.
// Run `pnpm package-check` to build the packages before packing and inspecting them.

import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";

type Packed = { name: string; version: string; filename: string; files: { path: string }[] };

function exportPaths(entry: unknown): string[] {
  if (typeof entry === "string") return [entry];
  return entry && typeof entry === "object" ? Object.values(entry).flatMap(exportPaths) : [];
}

function verifyContents(packs: Packed[]): void {
  const contents = new Map(packs.map((pack) => [pack.name, new Set(pack.files.map((file) => file.path))]));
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
}

function verifyConsumer(cwd: string, packs: Packed[]): void {
  const overrides = Object.fromEntries(packs.map((p) => [`${p.name}@${p.version}`, `file:./${basename(p.filename)}`]));
  const dependencies = Object.fromEntries(
    packs
      .filter((p) => ["@ptica/core", "@ptica/sdk", "@ptica/extension-office"].includes(p.name))
      .map((p) => [p.name, `file:./${basename(p.filename)}`]),
  );
  const { packageManager } = JSON.parse(readFileSync("package.json", "utf8"));
  writeFileSync(join(cwd, "package.json"), JSON.stringify({ name: "ptica-consumer-test", private: true, packageManager, dependencies }));
  writeFileSync(join(cwd, "pnpm-workspace.yaml"), JSON.stringify({ overrides }));
  copyFileSync(new URL("../tests/fixtures/packed-sdk.mjs", import.meta.url), join(cwd, "packed-sdk.mjs"));
  execFileSync("pnpm", ["install", "--prefer-offline", "--no-frozen-lockfile", "--ignore-scripts"], { cwd, stdio: "inherit" });
  execFileSync(process.execPath, ["packed-sdk.mjs"], { cwd, stdio: "inherit" });
}

const directory = mkdtempSync(join(tmpdir(), "ptica-pack-"));
try {
  const result: Packed | Packed[] = JSON.parse(
    execFileSync("pnpm", ["--filter", "./packages/**", "--recursive", "pack", "--pack-destination", directory, "--json"], {
      encoding: "utf8",
      maxBuffer: 8 * 1024 * 1024,
    }),
  );
  const packs = Array.isArray(result) ? result : [result];
  verifyContents(packs);
  verifyConsumer(directory, packs);
  console.log(`Verified ${packs.length} package tarballs and the installed headless SDK.`);
} finally {
  rmSync(directory, { recursive: true, force: true });
}
