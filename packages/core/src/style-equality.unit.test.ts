import { expect, it } from "vitest";
import { createTextStyle } from "./factory.ts";
import { TextStyle } from "./schema.ts";
import { canonicalJson, sameStyle } from "./text.ts";

it("書式の全プロパティ・入れ子・キー順の違いを既存のJSON比較と同じ意味で判定する", () => {
  const base = createTextStyle();
  const mutations: Record<keyof TextStyle, unknown> = {
    lang: "en-US",
    size: 2400,
    bold: true,
    italic: true,
    caps: "all",
    underline: "double",
    strike: true,
    baseline: 30000,
    characterSpacing: 200,
    kerning: 0,
    color: { kind: "rgb", value: "FF0000" },
    fonts: { latin: { kind: "name", value: "Arial" }, eastAsian: { kind: "name", value: "Meiryo" } },
    link: { url: "https://example.com" },
  };
  expect(Object.keys(mutations).sort()).toEqual(Object.keys(TextStyle.properties).sort());
  const variants = [
    base,
    createTextStyle(),
    Object.fromEntries(Object.entries(base).reverse()) as TextStyle,
    ...Object.entries(mutations).map(([k, v]) => ({ ...base, [k]: v }) as TextStyle),
    { ...base, color: { ...base.color, alpha: 100000 } },
    { ...base, fonts: { ...base.fonts, latin: { kind: "name", value: "minor" } as const } },
    { ...base, fonts: { ...base.fonts, eastAsian: { kind: "theme", value: "major" } as const } },
  ];
  for (const a of variants) for (const b of variants) expect(sameStyle(a, b)).toBe(canonicalJson(a) === canonicalJson(b));
});
