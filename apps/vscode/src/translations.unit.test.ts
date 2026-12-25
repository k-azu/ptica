import { readdirSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";

const read = (path: string) => readFileSync(new URL(path, import.meta.url), "utf8");
const json = (path: string) => JSON.parse(read(path)) as Record<string, string>;
const JAPANESE = /[ぁ-んァ-ヶ一-龠]/;

it("has the texts of the commands and the editor in English and in Japanese", () => {
  const used = [...read("../package.json").matchAll(/"%(.+?)%"/g)].map(([, key]) => key!);
  const english = json("../package.nls.json"),
    japanese = json("../package.nls.ja.json");
  expect(Object.keys(english).sort()).toEqual([...used].sort());
  expect(Object.keys(japanese)).toEqual(Object.keys(english));
  for (const text of Object.values(english)) expect(text).not.toMatch(JAPANESE);
  for (const text of Object.values(japanese)) expect(text).toMatch(JAPANESE);
  // A title that is not a key would stay English for everyone.
  expect(read("../package.json")).not.toMatch(/"title": "[^%]/);
});

it("translates each message of the code, with its values", () => {
  const messages = new Set<string>();
  for (const file of readdirSync(new URL(".", import.meta.url)).filter((name) => name.endsWith(".ts") && !name.endsWith(".test.ts"))) {
    const source = read(file);
    const found = [...source.matchAll(/\bl10n\.t\(\s*("(?:[^"\\]|\\.)*")/g)].map(([, text]) => JSON.parse(text!) as string);
    expect(found, `${file} translates texts that are written where they are used`).toHaveLength(source.split("l10n.t(").length - 1);
    for (const message of found) messages.add(message);
  }
  const translated = json("../l10n/bundle.l10n.ja.json");
  expect(Object.keys(translated).sort()).toEqual([...messages].sort());
  const values = (text: string) => (text.match(/\{\d+\}/g) ?? []).sort();
  for (const [message, text] of Object.entries(translated)) {
    expect(text).toMatch(JAPANESE);
    expect(values(text)).toEqual(values(message));
  }
});

it("shows no text in VS Code that is not translated", () => {
  for (const file of ["extension.ts", "failures.ts", "setup.ts", "slide-editor.ts"])
    expect(read(file), file).not.toMatch(
      /show(?:Information|Warning|Error)Message\(\s*["`]|(?:title|placeHolder|openLabel|saveLabel|prompt): ["`]/,
    );
});
