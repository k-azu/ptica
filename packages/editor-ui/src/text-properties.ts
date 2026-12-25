// The format of characters and of paragraphs, for the text of shapes and cells and for the text that is selected.
import {
  applyColorEdit,
  type Color,
  type Paragraph,
  sameJson,
  type TextBody,
  type TextFormat,
  type TextLink,
  type TextStyle,
  type TextStylePatch,
  type Theme,
  textFontName,
  underlineFor,
} from "@ptica/core/engine";
import { type BulletOptions, bulletFields, bulletSummary, indentFields, type ParagraphProps } from "./bullet-properties.ts";
import { colorEdit } from "./color-field.ts";
import { type FontFieldOptions, type FontSources, fontOf, fontValue } from "./font-picker.ts";
import { type ControlKeys, glyph, iconToggle, TEXT_ALIGN_ITEMS, TEXT_ANCHOR_ITEMS } from "./icon-controls.ts";
import type { ListItem } from "./list.ts";
import { type FieldOptions, PropertyFields } from "./property-fields.ts";
import { measure, SPACING_UNITS, type UnitName } from "./units.ts";

/** The text that the fields are for. */
export interface TextFields {
  /** The format as it is at that moment, which can be newer than the one the fields show. */
  format(): Pick<TextFormat, "style" | "paragraph" | "body"> | null;
  /** What differs within the text. */
  readonly mixed: ReadonlySet<string>;
  readonly theme: Theme;
  readonly fonts?: FontSources | undefined;
  apply(style: TextStylePatch, paragraph: ParagraphProps, anchor?: TextBody["anchor"]): void;
  /** Changes each color of the text, so that a new opacity leaves the colors as they are, and a new color the opacities. */
  applyColor?(map: (color: Color) => Color): void;
  /** Shows a field for each script, also while both have the same font. */
  readonly splitFonts: boolean;
  onSplitFonts(split: boolean): void;
  /** The link of the text, where it can have one. toggle opens the popover for it at a control, and closes it again. */
  readonly link?: { name(link: TextLink): string; toggle(control: HTMLElement): void };
}

/** The sizes that lists offer, in points. */
export const SIZE_ITEMS: readonly number[] = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 72, 96];
/** list: false leaves the values to a list beside the field. */
export const sizeField = (fields: PropertyFields, size: number, mixed: boolean, caption?: string, list = true): HTMLInputElement =>
  fields.number("size", "文字の大きさ(pt)", size, {
    unit: "textPt",
    min: 1,
    max: 4000,
    ...(list && { list: SIZE_ITEMS }),
    mixed,
    ...(caption !== undefined && { caption }),
  });

/** What a closed section says of the text. */
export function characterSummary({ style }: Pick<TextFormat, "style">, mixed: ReadonlySet<string>, theme: Theme): string {
  if (["latin", "eastAsian", "size"].some((key) => mixed.has(key))) return "混在";
  return `${textFontName(style, "eastAsian", theme)} ${measure(style.size, "textPt")}`;
}
export function paragraphSummary({ paragraph }: Pick<TextFormat, "paragraph">, mixed: ReadonlySet<string>): string {
  if (["align", "bullet", "lineSpacing"].some((key) => mixed.has(key))) return "混在";
  return [TEXT_ALIGN_ITEMS[paragraph.align].label, bulletSummary(paragraph.bullet)].filter(Boolean).join("・");
}

const LETTERS = [
  ["bold", "太字", "B", { fontWeight: "700" }, "bold"],
  ["italic", "斜体", "I", { fontStyle: "italic", fontFamily: "Georgia, serif" }, "italic"],
  ["underlineOn", "下線", "U", { textDecoration: "underline" }, "underline"],
  ["strike", "取り消し線", "S", { textDecoration: "line-through" }, undefined],
] as const satisfies readonly (readonly [string, string, string, Partial<CSSStyleDeclaration>, ControlKeys | undefined])[];

const BASELINES = { "0": "標準", "30000": "上付き", "-25000": "下付き" } as const;

export function characterFields(parent: HTMLElement, text: TextFields): void {
  const drawn = text.format();
  if (!drawn) return;
  const { style } = drawn;
  const { theme, mixed } = text;
  const doc = parent.ownerDocument;
  const fields = new PropertyFields(parent, undefined, text.fonts);
  const isMixed = (key: string) => ({ mixed: mixed.has(key) });

  const differ = !sameJson(style.fonts.latin, style.fonts.eastAsian) || mixed.has("latin") !== mixed.has("eastAsian");
  const split = differ || text.splitFonts;
  const font = (key: string, label: string, script: "latin" | "eastAsian", options: FieldOptions & FontFieldOptions) =>
    fields.font(key, label, fontValue(style.fonts[script]), { theme: { fonts: theme.fonts, script }, ...options });
  font("fonts", "フォント", "eastAsian", {
    mixed: mixed.has("latin") || mixed.has("eastAsian"),
    ...(differ && { instead: `${textFontName(style, "eastAsian", theme)}／${textFontName(style, "latin", theme)}` }),
  });
  fields.row("大きさ・色", () => {
    sizeField(fields, style.size, mixed.has("size"));
    fields.color("color", "文字の色", style.color, theme, isMixed("color"));
  });
  fields.joined(() => {
    const on = { bold: style.bold, italic: style.italic, underlineOn: style.underline !== "none", strike: style.strike };
    for (const [key, label, letter, css, keys] of LETTERS)
      iconToggle(fields.check(key, label, on[key]), glyph(doc, letter, css), { keys, ...isMixed(key) });
  });

  fields.details("文字の詳細", "textDetails");
  const held = (key: string, value: string) => (mixed.has(key) ? undefined : value);
  fields.row("下線", () =>
    fields.segments("underline", "下線の種類", { none: "なし", single: "一重", double: "二重" }, held("underline", style.underline)),
  );
  fields.row("上・下付き", () => fields.segments("baseline", "上付き・下付き", BASELINES, held("baseline", String(style.baseline))));
  if (!mixed.has("baseline") && !(style.baseline in BASELINES))
    fields.note(`今は${style.baseline > 0 ? "上" : "下"}に ${measure(Math.abs(style.baseline), "percent")}`);
  fields.select(
    "caps",
    "大文字",
    [
      ["none", "元のまま"],
      ["all", "すべて大文字"],
      ["small", "小型大文字"],
    ],
    style.caps ?? "none",
    isMixed("caps"),
  );
  fields.number("characterSpacing", "文字の間隔(pt)", style.characterSpacing, {
    unit: "textPt",
    min: -4000,
    max: 4000,
    step: 0.5,
    caption: "文字の間隔",
    ...isMixed("characterSpacing"),
  });
  const { link } = text;
  if (link)
    fields.opener("link", "リンク", style.link ? link.name(style.link) : "なし", (control) => link.toggle(control), isMixed("link"));
  const scripts = fields.check("scripts", "日本語と欧文を分ける", split, { rebuildOnChange: false });
  scripts.addEventListener("change", (event) => {
    event.stopPropagation();
    text.onSplitFonts(scripts.checked);
    const own = text.format()?.style.fonts;
    if (own && differ && !scripts.checked) text.apply({ fonts: { latin: own.eastAsian } }, {});
  });
  if (split) {
    font("eastAsian", "日本語フォント", "eastAsian", { caption: "日本語", ...isMixed("eastAsian") });
    font("latin", "欧文フォント", "latin", { caption: "欧文", ...isMixed("latin") });
  }

  fields.onChange((event) => {
    const { dirty } = fields;
    const edit = colorEdit(event, fields.fields.get("color") as HTMLInputElement);
    const own = text.format();
    if (!own) return;
    if (edit && edit.kind !== "none") {
      if (text.applyColor) text.applyColor((color) => applyColorEdit(color, edit));
      else text.apply({ color: applyColorEdit(own.style.color, edit) }, {});
      dirty.delete("color");
      return;
    }
    const chosen = (key: string) => fontOf(fields.value(key));
    const patch: TextStylePatch = {};
    if (dirty.has("fonts")) patch.fonts = { latin: chosen("fonts"), eastAsian: chosen("fonts") };
    else if (dirty.has("latin") || dirty.has("eastAsian"))
      patch.fonts = {
        ...(dirty.has("latin") && { latin: chosen("latin") }),
        ...(dirty.has("eastAsian") && { eastAsian: chosen("eastAsian") }),
      };
    if (dirty.has("size")) patch.size = fields.stored("size");
    for (const key of ["bold", "italic", "strike"] as const) if (dirty.has(key)) patch[key] = fields.checked(key);
    if (dirty.has("baseline")) patch.baseline = Number(fields.value("baseline"));
    if (dirty.has("caps")) patch.caps = fields.value("caps") as NonNullable<TextStyle["caps"]>;
    if (dirty.has("characterSpacing")) patch.characterSpacing = fields.stored("characterSpacing");
    if (dirty.has("underline")) patch.underline = fields.value("underline") as TextStyle["underline"];
    else if (dirty.has("underlineOn")) patch.underline = underlineFor(own.style, fields.checked("underlineOn"));
    if (Object.keys(patch).length) text.apply(patch, {});
  });
}

type Spacing = Paragraph["lineSpacing"];
/** A space that the person types with its unit: a part of a line in %, or a fixed one in pt. */
function spacingField(
  fields: PropertyFields,
  key: string,
  label: string,
  spacing: Spacing,
  options: { caption: string; mixed: boolean; list?: readonly (number | ListItem)[]; percent: [number, number]; points: [number, number] },
): void {
  const { percent, points, ...rest } = options;
  const kinds = { percent, points };
  const { kind } = spacing;
  const other = kind === "percent" ? "points" : "percent";
  const range = (kind: Spacing["kind"]) => ({ min: kinds[kind][0], max: kinds[kind][1] });
  fields.number(key, label, spacing.value, {
    unit: SPACING_UNITS[kind],
    ...range(kind),
    or: { unit: SPACING_UNITS[other], ...range(other) },
    ...rest,
  });
}
/** The space that a field of spacingField holds. */
function typedSpacing(fields: PropertyFields, key: string): Spacing {
  const { stored, unit } = fields.typed(key)!;
  const kind = (Object.entries(SPACING_UNITS) as [Spacing["kind"], UnitName][]).find(([, name]) => name === unit)![0];
  return { kind, value: stored };
}
const LINE_SPACINGS: readonly ListItem[] = [90, 100, 110, 120, 130, 150, 200].map((value) => ({
  value: `${value} %`,
  label: `${value} %`,
}));

export function paragraphFields(parent: HTMLElement, text: TextFields, bullets: BulletOptions): void {
  const drawn = text.format();
  if (!drawn) return;
  const { paragraph, body } = drawn;
  const { mixed } = text;
  const fields = new PropertyFields(parent);
  fields.row("揃え", () => fields.segments("align", "横揃え", TEXT_ALIGN_ITEMS, mixed.has("align") ? undefined : paragraph.align));
  fields.row("上下", () => fields.segments("anchor", "縦揃え", TEXT_ANCHOR_ITEMS, mixed.has("anchor") ? undefined : body.anchor));
  fields.onChange(() =>
    text.apply(
      {},
      fields.dirty.has("align") ? { align: fields.value("align") as Paragraph["align"] } : {},
      fields.dirty.has("anchor") ? (fields.value("anchor") as TextBody["anchor"]) : undefined,
    ),
  );
  bulletFields(parent, text, bullets);
  const spacing = new PropertyFields(parent);
  spacingField(spacing, "spacing", "行間", paragraph.lineSpacing, {
    caption: "行間",
    mixed: mixed.has("lineSpacing"),
    list: LINE_SPACINGS,
    percent: [1, 13200],
    points: [1, 1584],
  });
  spacing.row("段落の間", () => {
    for (const [key, label, caption] of [
      ["spaceBefore", "段落前の間隔", "前"],
      ["spaceAfter", "段落後の間隔", "後"],
    ] as const)
      spacingField(spacing, key, label, paragraph[key], { caption, mixed: mixed.has(key), percent: [0, 13200], points: [0, 1584] });
  });
  spacing.onChange(() => {
    const props: ParagraphProps = {};
    if (spacing.dirty.has("spacing")) props.lineSpacing = typedSpacing(spacing, "spacing");
    for (const key of ["spaceBefore", "spaceAfter"] as const) if (spacing.dirty.has(key)) props[key] = typedSpacing(spacing, key);
    if (Object.keys(props).length) text.apply({}, props);
  });
  indentFields(parent, text);
}
