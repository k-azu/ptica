// Check the exports, licenses, compiled files and declaration imports in package tarballs, and test an installed SDK
// and UI consumer.
// Run `pnpm package-check` to build the packages before packing and inspecting them.

import { execFileSync } from "node:child_process";
import { copyFileSync, existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { builtinModules } from "node:module";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { parseImports } from "./dependency-policy.ts";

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
    // A strict installation, such as pnpm with hoist: false, resolves only the packages that a package declares.
    const declared = new Set([manifest.name, ...Object.keys({ ...manifest.dependencies, ...manifest.peerDependencies })]);
    for (const path of exportPaths(manifest.publishConfig?.exports ?? manifest.exports)) {
      if (!files.has(path.replace(/^\.\//, ""))) throw new Error(`${manifest.name}: missing export ${path}`);
    }
    for (const path of files) {
      if (/(?:\.test\.(?:ts|js)(?:\.map)?$|\.tsbuildinfo$)/u.test(path)) throw new Error(`${manifest.name}: unexpected file ${path}`);
      if (path.endsWith(".d.ts"))
        for (const [, specifier] of readFileSync(join(directory, path), "utf8").matchAll(/(?:\bfrom|\bimport\()\s*"([^".][^"]*)"/gu)) {
          const name = specifier!.split("/", specifier!.startsWith("@") ? 2 : 1).join("/");
          if (!declared.has(name) && !specifier!.startsWith("node:") && !builtinModules.includes(name))
            throw new Error(`${manifest.name}: ${path} refers to ${specifier}, which the package does not declare as a dependency`);
        }
      const output = /^dist\/(.+?)(?:\.d\.ts|\.js)(?:\.map)?$/u.exec(path);
      if (output && ![".ts", ".tsx", ".js", ".d.ts"].some((ext) => existsSync(join(directory, "src", output[1] + ext)))) {
        throw new Error(`${manifest.name}: stale compiler output ${path}. Remove the package's dist directory and rebuild.`);
      }
    }
  }
}

/** The programs of the installed consumer: a headless SDK host and a type-checked UI host. */
const CONSUMER_FILES = ["packed-sdk.mjs", "packed-ui.ts"];

function verifyConsumer(cwd: string, packs: Packed[]): void {
  const overrides = Object.fromEntries(
    packs.flatMap((p) => {
      const target = `file:./${basename(p.filename)}`;
      const entries: [string, string][] = [[`${p.name}@${p.version}`, target]];
      // @ptica/extension-vega-lite aliases "vega" to @ptica/vega-runtime; redirect the aliased dependency to its local tarball.
      if (p.name === "@ptica/vega-runtime") entries.push(["@ptica/extension-vega-lite>vega", target]);
      return entries;
    }),
  );
  // The consumer depends on the packages that its two programs import. The others install as their dependencies.
  const imported = CONSUMER_FILES.flatMap((file) =>
    parseImports(readFileSync(new URL(`../tests/fixtures/${file}`, import.meta.url), "utf8")).map(({ specifier }) => specifier),
  );
  const dependencies = Object.fromEntries(
    packs
      .filter((p) => imported.some((specifier) => specifier === p.name || specifier.startsWith(`${p.name}/`)))
      .map((p) => [p.name, `file:./${basename(p.filename)}`]),
  );
  const root = JSON.parse(readFileSync("package.json", "utf8"));
  // The UI consumer is type-checked with the repository's TypeScript, against the declarations in the tarballs.
  const devDependencies = { typescript: root.devDependencies.typescript, "@types/node": root.devDependencies["@types/node"] };
  writeFileSync(
    join(cwd, "package.json"),
    JSON.stringify({
      name: "ptica-consumer-test",
      private: true,
      type: "module",
      packageManager: root.packageManager,
      dependencies,
      devDependencies,
    }),
  );
  writeFileSync(join(cwd, "pnpm-workspace.yaml"), JSON.stringify({ overrides }));
  writeFileSync(
    join(cwd, "tsconfig.json"),
    JSON.stringify({
      compilerOptions: {
        target: "es2023",
        module: "nodenext",
        lib: ["es2023", "dom", "dom.iterable"],
        types: ["node"],
        strict: true,
        noEmit: true,
        // Check the packed declarations too, so a reference to a file or type that a tarball lacks fails.
        skipLibCheck: false,
      },
      files: ["packed-ui.ts"],
    }),
  );
  for (const file of CONSUMER_FILES) copyFileSync(new URL(`../tests/fixtures/${file}`, import.meta.url), join(cwd, file));
  execFileSync("pnpm", ["install", "--prefer-offline", "--no-frozen-lockfile", "--ignore-scripts"], { cwd, stdio: "inherit" });
  execFileSync(process.execPath, ["packed-sdk.mjs"], { cwd, stdio: "inherit" });
  execFileSync("pnpm", ["exec", "tsc", "-p", "tsconfig.json"], { cwd, stdio: "inherit" });
  execFileSync(process.execPath, ["packed-ui.ts"], { cwd, stdio: "inherit" });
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
  console.log(`Verified ${packs.length} package tarballs, the installed headless SDK and the installed UI packages.`);
} finally {
  rmSync(directory, { recursive: true, force: true });
}
