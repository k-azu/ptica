// Tables between the values of the document and the values that OOXML writes for them. Export and import read the same
// table, so a value cannot be written one way and read back another.
import { type FontRef, OperationError, type Paragraph, type TextBody, type TextStyle, type ThemeColorName } from "@ptica/core/app-api";
import type { ChartData } from "@ptica/drawingml/chart";

/** A schema of literal values, as TypeBox writes a union of literals or an enum. */
type Literals<T extends string> = { readonly anyOf: readonly { readonly const: T }[] } | { readonly enum: readonly T[] };

/** The values that a schema of literals allows, so that import accepts exactly the values the document does. */
export function literals<T extends string>(schema: Literals<T>): ReadonlySet<T> {
  return new Set("enum" in schema ? schema.enum : schema.anyOf.map((s) => s.const));
}

/** Whether value is one of values, typed as that value. */
export function isOneOf<T extends string>(values: ReadonlySet<T>, value: string | undefined): value is T {
  return (values as ReadonlySet<string | undefined>).has(value);
}

/** value when it is one of values, otherwise fallback. */
export function oneOf<T extends string>(values: ReadonlySet<T>, value: string | undefined, fallback: T): T {
  return isOneOf(values, value) ? value : fallback;
}

/** A one-to-one table between document values and OOXML values. */
class EnumTable<T extends string> {
  readonly #xml: Readonly<Record<T, string>>;
  readonly #values = new Map<string, T>();
  /** aliases are other OOXML values that import reads as a document value. */
  constructor(xml: Readonly<Record<T, string>>, aliases: Readonly<Record<string, T>> = {}) {
    this.#xml = xml;
    for (const [value, written] of Object.entries(xml) as [T, string][]) {
      if (this.#values.has(written)) throw new OperationError("duplicate-value", `Two document values write ${written}.`);
      this.#values.set(written, value);
    }
    for (const [written, value] of Object.entries(aliases)) this.#values.set(written, value);
  }
  /** The OOXML value that export writes for value. */
  xml(value: T): string {
    return this.#xml[value];
  }
  /** The document value that an OOXML value stands for, or undefined for a value the document cannot hold. */
  value(written: string | undefined): T | undefined {
    return written === undefined ? undefined : this.#values.get(written);
  }
  /** The pairs of document and OOXML values, in table order. */
  entries(): [T, string][] {
    return Object.entries(this.#xml) as [T, string][];
  }
}

/** a:bodyPr and a:tcPr anchor. */
export const TEXT_ANCHOR = new EnumTable<TextBody["anchor"]>({ top: "t", middle: "ctr", bottom: "b" });
/** a:pPr algn. */
export const PARAGRAPH_ALIGN = new EnumTable<Paragraph["align"]>({ left: "l", center: "ctr", right: "r", justify: "just" });
/** a:pPr fontAlgn. The document has no setting for auto. */
export const FONT_ALIGN = new EnumTable<NonNullable<Paragraph["fontAlign"]>>({ top: "t", middle: "ctr", baseline: "base", bottom: "b" });
/** a:tab algn. */
export const TAB_ALIGN = new EnumTable<NonNullable<Paragraph["tabs"]>[number]["align"]>({
  left: "l",
  center: "ctr",
  right: "r",
  decimal: "dec",
});
/** a:rPr u. */
export const UNDERLINE = new EnumTable<TextStyle["underline"]>({ none: "none", single: "sng", double: "dbl" });

/** a:rPr strike. The document keeps whether text is struck through, so a double strike reads as struck. */
export const strikeXml = (strike: boolean) => (strike ? "sngStrike" : "noStrike");
export const isStruck = (written: string) => written !== strikeXml(false);

const THEME_FONT = new EnumTable<Extract<FontRef, { kind: "theme" }>["value"]>({ major: "mj", minor: "mn" });
/** The typeface that refers to a theme font, such as +mj-lt for the Latin major font. */
export const themeTypeface = (font: Extract<FontRef, { kind: "theme" }>["value"], script: "lt" | "ea") =>
  `+${THEME_FONT.xml(font)}-${script}`;
/** The theme font that a typeface such as +mn-ea refers to, or undefined for another typeface. */
export const typefaceTheme = (typeface: string | undefined) =>
  typeface?.[0] === "+" && typeface[3] === "-" ? THEME_FONT.value(typeface.slice(1, 3)) : undefined;

/**
 * PowerPoint's color map, from each theme color to the name that slides use for it (p:clrMap). Slides write tx1 and bg1
 * for dk1 and lt1, and import reads those names back through the map.
 */
export const COLOR_MAP = new EnumTable<ThemeColorName>({
  lt1: "bg1",
  dk1: "tx1",
  lt2: "bg2",
  dk2: "tx2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
});

/** c:dLblPos. */
export const CHART_LABEL_POSITION = new EnumTable<NonNullable<NonNullable<ChartData["dataLabels"]>["position"]>>({
  center: "ctr",
  insideEnd: "inEnd",
  insideBase: "inBase",
  outsideEnd: "outEnd",
  above: "t",
  below: "b",
  left: "l",
  right: "r",
});
/** c:legendPos. The document has no corner position, so the top right corner reads as right. */
export const LEGEND_POSITION = new EnumTable<Exclude<NonNullable<ChartData["legend"]>, "none">>(
  { top: "t", bottom: "b", left: "l", right: "r" },
  { tr: "right" },
);
