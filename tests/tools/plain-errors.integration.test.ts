// A host branches on the code of an error that a package throws. This check fails when the source of a package throws an
// Error without a code, such as `new Error(...)`, so a new one cannot reach a host unnoticed.
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join, relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { expect, it } from "vitest";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));
const PACKAGES = readdirSync(join(root, "packages"), { withFileTypes: true })
  .filter((entry) => entry.isDirectory() && existsSync(join(root, "packages", entry.name, "src")))
  .map((entry) => `packages/${entry.name}/src`);
const PLAIN = /(?<![\w$.])(?:new\s+)?(?:Error|TypeError|RangeError|SyntaxError|ReferenceError)\s*\(/g;

function plainErrors(source: string): number {
  return source.match(PLAIN)?.length ?? 0;
}

function sources(directory: string): string[] {
  return readdirSync(directory, { withFileTypes: true, recursive: true })
    .filter((entry) => entry.isFile() && entry.name.endsWith(".ts") && !entry.name.endsWith(".test.ts"))
    .map((entry) => join(entry.parentPath, entry.name));
}

it("finds the errors that carry no code, and not the coded ones", () => {
  expect(plainErrors('throw new Error("a"); throw TypeError("b"); reject(new RangeError("c"));')).toBe(3);
  expect(plainErrors('throw new OperationError("not-found", "a"); throw new TextRangeError("b"); class X extends Error {}')).toBe(0);
});

it("throws only coded errors from the packages", () => {
  expect(PACKAGES).toEqual(expect.arrayContaining(["packages/canvas/src", "packages/drawingml/src", "packages/editor-ui/src"]));
  const found: Record<string, number> = {};
  for (const file of PACKAGES.flatMap((directory) => sources(join(root, directory)))) {
    const count = plainErrors(readFileSync(file, "utf8"));
    if (count) found[relative(root, file).replaceAll("\\", "/")] = count;
  }
  expect(found, "Throw an OperationError with a code, or show a panel's own message without throwing it").toEqual({});
});
