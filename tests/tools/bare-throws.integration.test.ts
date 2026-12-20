// A bare `.toThrow()` passes for any error, so a test that should check one refusal keeps passing when the code fails
// for an unrelated reason. This check fails when a test asserts a throw without naming the error by its code, class or
// message. `.not.toThrow()` stays allowed.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));
const self = fileURLToPath(import.meta.url);
const SKIPPED = new Set(["node_modules", "dist", "out"]);
const BARE = /(?<!\.not\s*)\.toThrow(?:Error)?\(\s*\)/g;
const ALLOWED: Record<string, number> = {
  // packages/host-tools belongs to another PR of this wave.
  "packages/host-tools/src/image-proposal.unit.test.ts": 1,
  "packages/host-tools/src/overlapping-edits.integration.test.ts": 1,
  "packages/host-tools/src/session.integration.test.ts": 1,
};

function bareThrows(source: string): number {
  return source.match(BARE)?.length ?? 0;
}

function sources(directory: string): string[] {
  return readdirSync(directory, { withFileTypes: true }).flatMap((entry) => {
    const path = join(directory, entry.name);
    if (entry.isDirectory()) return SKIPPED.has(entry.name) || entry.name.startsWith(".") ? [] : sources(path);
    return /\.[cm]?tsx?$/.test(entry.name) && path !== self ? [path] : [];
  });
}

it("finds the bare throw assertions, and not the negated or named ones", () => {
  expect(bareThrows("expect(f).toThrow(); expect(g).toThrowError( ); await expect(p).rejects.toThrow();")).toBe(3);
  expect(bareThrows("expect(() =>\n  run(),\n).toThrow(\n);")).toBe(1);
  expect(
    bareThrows('expect(f).not.toThrow(); expect(g).not\n  .toThrow(); expect(h).toThrow("limit"); expect(i).toThrow(TypeError);'),
  ).toBe(0);
});

it("names the error in every throw assertion", () => {
  const packages = readdirSync(join(root, "packages")).flatMap((name) => [`packages/${name}/src`, `packages/${name}/test`]);
  const files = [...packages, "apps", "tests"]
    .map((directory) => join(root, directory))
    .filter((directory) => existsSync(directory))
    .flatMap(sources)
    .map((file) => relative(root, file).replaceAll("\\", "/"));
  expect(files).toEqual(
    expect.arrayContaining([
      "packages/core/src/table.integration.test.ts",
      "apps/vscode/src/setup.integration.test.ts",
      "tests/tools/plain-errors.integration.test.ts",
    ]),
  );
  const found: Record<string, number> = {};
  for (const file of files) {
    const count = bareThrows(readFileSync(join(root, file), "utf8"));
    if (count) found[file] = count;
  }
  expect(found, "Name the expected error, for example toThrow(expect.objectContaining({ code })), a class or a message").toEqual(ALLOWED);
});
