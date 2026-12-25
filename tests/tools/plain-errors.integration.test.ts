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

/** The source files of a package: TypeScript and JavaScript, without declarations and tests. */
function isSource(name: string): boolean {
  return /\.(?:ts|js|mjs|cjs)$/.test(name) && !/\.d\.ts$|\.test\.[cm]?[jt]s$/.test(name);
}

function sources(directory: string): string[] {
  return readdirSync(directory, { withFileTypes: true, recursive: true })
    .filter((entry) => entry.isFile() && isSource(entry.name))
    .map((entry) => join(entry.parentPath, entry.name));
}

it("finds the errors that carry no code, and not the coded ones", () => {
  expect(plainErrors('throw new Error("a"); throw TypeError("b"); reject(new RangeError("c"));')).toBe(3);
  expect(plainErrors('throw new OperationError("not-found", "a"); throw new TextRangeError("b"); class X extends Error {}')).toBe(0);
});

it("reads the TypeScript and JavaScript sources, and not declarations or tests", () => {
  expect(["a.ts", "a.js", "a.mjs", "a.cjs"].filter(isSource)).toEqual(["a.ts", "a.js", "a.mjs", "a.cjs"]);
  expect(["a.d.ts", "a.unit.test.ts", "a.integration.test.js", "a.json", "a.md"].filter(isSource)).toEqual([]);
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

// The message of a coded error is for a host and for logs, so it is English. The editor UI shows a person its own
// Japanese text for the code instead.
const JAPANESE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
const CODED = /(?<![\w$.])new\s+(?:[A-Z]\w*Error|Refusal)\s*\(/g;

/** The arguments of each coded error that hold Japanese. */
function japaneseMessages(source: string): string[] {
  const found: string[] = [];
  for (const match of source.matchAll(CODED)) {
    const start = match.index + match[0].length;
    let end = start;
    for (let depth = 1; end < source.length && depth > 0; end++) {
      if (source[end] === "(") depth++;
      else if (source[end] === ")") depth--;
    }
    const args = source.slice(start, end - 1);
    if (JAPANESE.test(args)) found.push(args);
  }
  return found;
}

it("finds the coded errors whose arguments hold Japanese, and not the English ones", () => {
  const japanese = 'throw new OperationError("a", text("画像", id)); throw new Refusal("b", "一致しません"); new TextRangeError(\n"カ");';
  expect(japaneseMessages(japanese)).toHaveLength(3);
  expect(japaneseMessages('throw new OperationError("a", text("Image", id)); showMessage("数値を入力してください");')).toEqual([]);
});

it("throws coded errors with English messages from the packages", () => {
  const found: Record<string, string[]> = {};
  for (const file of PACKAGES.flatMap((directory) => sources(join(root, directory)))) {
    const messages = japaneseMessages(readFileSync(file, "utf8"));
    if (messages.length) found[relative(root, file).replaceAll("\\", "/")] = messages;
  }
  expect(found, "Write the message in English, and show a person the Japanese text of the editor UI for its code").toEqual({});
});
