import { expect, it } from "vitest";
import { createParagraph, createTextBody, createTextRun, createTextStyle } from "./factory.ts";
import { TextStyle } from "./schema.ts";
import { canonicalJson, formatText, normalizeParagraph, sameStyle } from "./text.ts";

it("matches canonical JSON equality across all TextStyle properties, nested fields, and key orders", () => {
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
    { ...base, color: { ...base.color, transforms: [] } },
    { ...base, color: { ...base.color, transforms: [{ kind: "lumMod" as const, value: 80000 }] } },
    { ...base, color: { ...base.color, transforms: [{ kind: "lumMod" as const, value: 60000 }] } },
    { ...base, color: { ...base.color, transforms: [{ kind: "shade" as const, value: 80000 }] } },
    {
      ...base,
      color: {
        ...base.color,
        transforms: [
          { kind: "lumMod" as const, value: 60000 },
          { kind: "lumOff" as const, value: 40000 },
        ],
      },
    },
    {
      ...base,
      color: {
        ...base.color,
        transforms: [
          { kind: "lumOff" as const, value: 40000 },
          { kind: "lumMod" as const, value: 60000 },
        ],
      },
    },
    { ...base, fonts: { ...base.fonts, latin: { kind: "name", value: "minor" } as const } },
    { ...base, fonts: { ...base.fonts, eastAsian: { kind: "theme", value: "major" } as const } },
  ];
  for (const a of variants) for (const b of variants) expect(sameStyle(a, b)).toBe(canonicalJson(a) === canonicalJson(b));
});

it("keeps adjacent runs separate when only color.transforms differ during normalization and formatting", () => {
  const baseColor = { kind: "theme" as const, value: "accent1" as const };
  const tintedColor = {
    kind: "theme" as const,
    value: "accent1" as const,
    transforms: [
      { kind: "lumMod" as const, value: 60000 },
      { kind: "lumOff" as const, value: 40000 },
    ],
  };
  const paragraph = createParagraph([createTextRun("base", { color: baseColor }), createTextRun("tint", { color: tintedColor })]);
  const normalized = normalizeParagraph(paragraph);
  expect(normalized.inlines).toHaveLength(2);
  expect(normalized.inlines[0]!.style.color).toEqual(baseColor);
  expect(normalized.inlines[1]!.style.color).toEqual(tintedColor);

  const formatted = formatText(createTextBody([createParagraph([createTextRun("hello world", { color: baseColor })])]), 6, 11, {
    color: tintedColor,
  });
  expect(formatted.paragraphs[0]!.inlines).toHaveLength(2);
  expect(formatted.paragraphs[0]!.inlines[0]!.style.color).toEqual(baseColor);
  expect(formatted.paragraphs[0]!.inlines[1]!.style.color).toEqual(tintedColor);
});
