import { Color, type FontRef, type Line, type Paragraph, points, type ShapeElement, TextBody, ThemeColorName } from "@ptica/core/engine";
import { type Static, Type } from "typebox";

export const ContentColor = Type.Union([Type.String({ pattern: "^[0-9A-Fa-f]{6}$" }), ThemeColorName, Color], {
  description:
    "A theme color name such as accent1 or dk1, a tinted or shaded Color from read_deck with includePalette, or a fixed six-digit RGB value. Theme colors follow the master palette.",
});
export type ContentColor = Static<typeof ContentColor>;
const THEME_COLOR_NAMES = new Set<string>(ThemeColorName.anyOf.map((t) => t.const as string));
/**
 * 低水準の書式（setTextStyle・formatText）のcolorに文字列が来たとき、高水準の操作と同じ略記として扱う。
 * 6桁の16進（#は省略可）またはテーマ色名だけを変換し、それ以外はそのまま返してスキーマの検査に任せる。
 */
export function colorShorthand(input: unknown): unknown {
  if (typeof input !== "string") return input;
  if (THEME_COLOR_NAMES.has(input)) return { kind: "theme", value: input };
  const hex = /^#?([0-9A-Fa-f]{6})$/.exec(input);
  return hex ? { kind: "rgb", value: hex[1]!.toUpperCase() } : input;
}

export function contentColor(input: ContentColor): Color {
  if (typeof input !== "string") return input;
  return THEME_COLOR_NAMES.has(input) ? { kind: "theme", value: input as ThemeColorName } : { kind: "rgb", value: input.toUpperCase() };
}

/** フォント名、またはテーマの見出し（major）・本文（minor）のフォント。テーマを指定すると所属マスターのフォントに追従する。 */
export const ContentFont = Type.Union(
  [
    Type.String({ minLength: 1 }),
    Type.Object(
      { kind: Type.Literal("theme"), value: Type.Union([Type.Literal("major"), Type.Literal("minor")]) },
      { additionalProperties: false },
    ),
  ],
  {
    description:
      'A font name from read_deck.fontCatalog or a theme font, e.g. {kind:"theme",value:"major"} for headings or minor for body text.',
  },
);
export type ContentFont = Static<typeof ContentFont>;
export function contentFonts(input: ContentFont): { latin: FontRef; eastAsian: FontRef } {
  const ref: FontRef = typeof input === "string" ? { kind: "name", value: input } : { kind: "theme", value: input.value };
  return { latin: ref, eastAsian: ref };
}

interface ParagraphInput {
  align?: Paragraph["align"];
  lineSpacing?: number;
  spaceBefore?: number;
  spaceAfter?: number;
}
export function paragraphProps(input: ParagraphInput): Partial<Omit<Paragraph, "inlines" | "endStyle">> {
  const props: Partial<Omit<Paragraph, "inlines" | "endStyle">> = {};
  if (input.align !== undefined) props.align = input.align;
  for (const key of ["lineSpacing", "spaceBefore", "spaceAfter"] as const)
    if (input[key] !== undefined) props[key] = { kind: "points", value: Math.round(input[key] * 100) };
  return props;
}
interface AppearanceInput {
  fill?: ContentColor | null;
  line?: { color?: ContentColor; width?: number; dash?: Extract<Line, { kind: "solid" }>["dash"] } | null;
}
export function appearanceProps(input: AppearanceInput, previous: Line = { kind: "none" }): Partial<Pick<ShapeElement, "fill" | "line">> {
  const props: Partial<Pick<ShapeElement, "fill" | "line">> = {};
  if (input.fill !== undefined) props.fill = input.fill === null ? { kind: "none" } : { kind: "solid", color: contentColor(input.fill) };
  if (input.line !== undefined)
    props.line =
      input.line === null
        ? { kind: "none" }
        : {
            kind: "solid",
            color: { kind: "theme", value: "dk1" },
            width: points(1),
            dash: "solid",
            headEnd: { type: "none", width: "med", length: "med" },
            tailEnd: { type: "none", width: "med", length: "med" },
            ...(previous.kind === "solid" ? previous : {}),
            ...(input.line.color !== undefined ? { color: contentColor(input.line.color) } : {}),
            ...(input.line.width !== undefined ? { width: points(input.line.width) } : {}),
            ...(input.line.dash !== undefined ? { dash: input.line.dash } : {}),
          };
  return props;
}

const inset = Type.Optional(
  Type.Number({ minimum: 0, maximum: 100000, description: "Insets in points. Omitted sides retain their values." }),
);
export const textPlacement = {
  verticalAlign: Type.Optional(TextBody.properties.anchor),
  insets: Type.Optional(
    Type.Object({ top: inset, right: inset, bottom: inset, left: inset }, { additionalProperties: false, minProperties: 1 }),
  ),
};
interface TextPlacementInput {
  verticalAlign?: TextBody["anchor"];
  insets?: Partial<Record<keyof TextBody["insets"], number>>;
}
export function textPlacementProps(input: TextPlacementInput, previous: TextBody["insets"]): Partial<Pick<TextBody, "anchor" | "insets">> {
  return {
    ...(input.verticalAlign !== undefined ? { anchor: input.verticalAlign } : {}),
    ...(input.insets !== undefined
      ? {
          insets: {
            ...previous,
            ...Object.fromEntries(Object.entries(input.insets).map(([key, value]) => [key, points(value)])),
          },
        }
      : {}),
  };
}
