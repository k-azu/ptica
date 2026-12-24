// An error reaches a person as a sentence that its code decides: what to do next, or, for a cause that the person cannot
// act on, only to try again. This check fails when a code has no line in the table of its layer, so that whoever adds a
// code decides which of the two it is.
import { readdirSync, readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { failureAdvice } from "@ptica/canvas";
import { OperationError } from "@ptica/core/app-api";
import { expect, it } from "vitest";
import { EDITOR_ADVICE, FILE_ADVICE } from "./failure.ts";

const root = resolve(fileURLToPath(new URL("../..", import.meta.url)));
const PACKAGES = readdirSync(root);
const CANVAS = ["core", "interaction", "text-editor", "renderer", "canvas"];
const FILE = ["zip", "document"];
/** What an agent asks for goes back to it as the result of its tool, and not to the person. */
const FOR_AGENTS = ["host-tools", "llm-tools"];
const EDITOR = PACKAGES.filter((name) => ![...CANVAS, ...FILE, ...FOR_AGENTS].includes(name));

// An error with a code, a helper of the zip package that throws one, and a diagnostic that refuses a transaction.
const THROWN = /(?:\bnew\s+(?:[A-Z]\w*Error|Refusal)|\bthrow (?:this\.#)?error)\s*\(\s*"([a-z][a-z0-9-]*)"/g;
const REFUSING = /\bseverity: "error",\s*code: "([a-z][a-z0-9-]*)"|\bcode: "([a-z][a-z0-9-]*)",\s*severity: "error"/g;

const codes = (source: string) => [...source.matchAll(THROWN), ...source.matchAll(REFUSING)].map((match) => match[1] ?? match[2]!);

function sourcesOf(packages: readonly string[]): string[] {
  return packages.flatMap((name) =>
    readdirSync(join(root, name, "src"), { withFileTypes: true, recursive: true })
      .filter(({ name }) => /\.(?:ts|js|mjs)$/.test(name) && !/\.test\.ts$|\.d\.ts$/.test(name))
      // The application that imports a PPTX tells of it, before there is an editor.
      .filter(({ parentPath }) => !parentPath.endsWith(join("ooxml", "src", "import")))
      .filter(({ name }) => name !== "failure.ts")
      .map(({ parentPath, name }) => readFileSync(join(parentPath, name), "utf8")),
  );
}

it("finds the codes of errors and of the diagnostics that refuse a transaction", () => {
  expect(codes('throw new OperationError(\n  "a-b", "x"); new Refusal("c", "x"); throw this.#error("d", "x");')).toEqual(["a-b", "c", "d"]);
  expect(codes('[{ severity: "error", code: "e", message }, { severity: "warning", code: "f" }]')).toEqual(["e"]);
});

it.each([
  { layer: "canvas", packages: CANVAS, tables: [] },
  { layer: "editor", packages: EDITOR, tables: [EDITOR_ADVICE] },
  { layer: "file", packages: FILE, tables: [FILE_ADVICE] },
])("has a sentence, or no advice on purpose, for each code of the $layer layer", ({ packages, tables }) => {
  const found = [...new Set(sourcesOf(packages).flatMap(codes))];
  expect(found.length).toBeGreaterThan(5);
  const advice = new Map(found.map((code) => [code, failureAdvice(new OperationError(code, ""), ...tables)]));
  const missing = found.filter((code) => advice.get(code) === undefined);
  expect(missing, "Say in the table of the layer what the person can do next, or null when they can only try again").toEqual([]);
  // Whole sentences in the words of the UI, without the code or its English.
  for (const text of advice.values()) if (text) expect(text).toMatch(/^[^!！]*ください。$/u);
});

it("has no line for a code that nothing throws", () => {
  const source = sourcesOf(PACKAGES).join("\n");
  const unused = Object.keys({ ...EDITOR_ADVICE, ...FILE_ADVICE }).filter((code) => !source.includes(`"${code}"`));
  expect(unused).toEqual([]);
});
