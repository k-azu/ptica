// The line of shapes and images, and the ends of lines.
import {
  applyLineEdit,
  type Deck,
  EMU_PER_POINT,
  type Line,
  type LineEnd,
  type LinePatch,
  type Operation,
  patchLine,
  type ShapeElement,
  type SlideElement,
  sameJson,
  selectionFormat,
} from "@ptica/core/engine";
import { attachPaint, colorEdit, type PaintSource } from "./color-field.ts";
import { lineEndSizes, linePreview, routingPreview, widthPreview } from "./line-preview.ts";
import type { ListItem } from "./list.ts";
import type { PropertyFields } from "./property-fields.ts";
import { measure } from "./units.ts";

/** A change of a line, made from the line as it is when the change applies. */
type LineEdit = (line: Line) => Line;
type SolidLine = Extract<Line, { kind: "solid" }>;
const NONE = { kind: "none" } as const;

/** The edit that changes the lines of the elements that have one. */
export const lineEdit =
  (ids: readonly string[], edit: LineEdit) =>
  (deck: Deck): Operation[] =>
    selectionFormat(deck, ids).elements.flatMap((el) => {
      if (el.type !== "shape" && el.type !== "image") return [];
      const line = edit(el.line);
      return line === el.line ? [] : [{ type: "setElementProps", elementId: el.id, props: { line } }];
    });
export const linesOf = (elements: readonly SlideElement[]): Line[] =>
  elements.flatMap((element) => (element.type === "shape" || element.type === "image" ? [element.line] : []));

const DEFAULT_LINE: SolidLine = {
  kind: "solid",
  color: { kind: "theme", value: "dk1" },
  width: EMU_PER_POINT,
  dash: "solid",
  headEnd: { type: "none", width: "med", length: "med" },
  tailEnd: { type: "none", width: "med", length: "med" },
};

export const LINE_DASHES = [
  ["solid", "実線"],
  ["sysDot", "点線"],
  ["sysDash", "短い破線"],
  ["dash", "破線"],
  ["lgDash", "長い破線"],
  ["dashDot", "一点鎖線"],
] as const;
export const LINE_ENDS = [
  ["none", "なし"],
  ["triangle", "三角"],
  ["arrow", "矢印"],
  ["stealth", "くさび"],
  ["diamond", "ひし形"],
  ["oval", "丸"],
] as const;
export const ROUTINGS = [
  ["straight", "直線"],
  ["elbow", "折れ線"],
  ["auto", "自動折れ線"],
] as const;
export const dashPicture = (dash: string, doc: Document): Node => linePreview(doc, dash, "dash");
export const routingPicture = (routing: string, doc: Document): Node => routingPreview(doc, routing);

/** The widths that lists offer, in points. */
export const WIDTH_ITEMS: readonly ListItem[] = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((width) => ({
  value: String(width),
  label: `${width} pt`,
  picture: (doc) => widthPreview(doc, width),
}));

/** What the lines of the selection have in common. The fields start from the first line that shows. */
interface LineFormat {
  readonly shown: Line;
  /** What differs. */
  readonly mixed: ReadonlySet<"color" | "width" | "dash">;
}
export function lineFormat(lines: readonly Line[]): LineFormat {
  const differs = (part: (line: SolidLine) => unknown) => {
    const values = lines.map((line) => (line.kind === "solid" ? part(line) : null));
    return values.some((value) => !sameJson(value, values[0]));
  };
  return {
    shown: lines.find((line) => line.kind === "solid") ?? lines[0]!,
    mixed: new Set((["color", "width", "dash"] as const).filter((key) => differs((line) => line[key]))),
  };
}
/** What a closed section says of the lines. */
export function lineSummary({ shown, mixed }: LineFormat): string {
  if (mixed.size) return "混在";
  if (shown.kind === "none") return "なし";
  const dash = shown.dash === "solid" ? "" : ` ${LINE_DASHES.find(([value]) => value === shown.dash)?.[1] ?? shown.dash}`;
  return `${measure(shown.width, "pt")}${dash}`;
}

/** What the color popover offers for a line. */
export const lineSource = ({ shown }: LineFormat, apply: (edit: LineEdit) => void): PaintSource => ({
  kind: shown.kind,
  kinds: ["none", "solid"],
  choose: (kind) => apply((own) => (kind === "none" ? NONE : own.kind === "none" ? DEFAULT_LINE : own)),
});

/** The color, the width and the dash of a line. Without a line there is only the color, which brings one back. */
export function lineFields(fields: PropertyFields, format: LineFormat, { theme }: Deck, apply: (edit: LineEdit) => void): void {
  const { shown, mixed } = format;
  const solid = shown.kind === "solid" ? shown : undefined;
  const color = fields.color("line", "線の色", solid?.color, theme, { caption: "色", mixed: mixed.has("color") });
  attachPaint(color, lineSource(format, apply));
  if (solid)
    fields.row("太さ・種類", () => {
      lineWidthField(fields, solid.width, mixed.has("width"));
      fields.select("dash", "線の種類", LINE_DASHES, solid.dash, { picture: dashPicture, mixed: mixed.has("dash") });
    });
  fields.onChange((event) => {
    const edit = colorEdit(event, color);
    if (edit) {
      apply((own) => applyLineEdit(own, edit));
      return;
    }
    const patch: LinePatch = {};
    if (fields.dirty.has("lineWidth")) patch.width = fields.stored("lineWidth");
    if (fields.dirty.has("dash")) patch.dash = fields.value("dash") as SolidLine["dash"];
    apply((own) => patchLine(own, patch));
  });
}
/** list: false leaves the values to a list beside the field. */
export const lineWidthField = (fields: PropertyFields, width: number, mixed = false, caption?: string, list = true): HTMLInputElement =>
  fields.number("lineWidth", "線の太さ(pt)", width, {
    unit: "pt",
    min: 0,
    ...(list && { list: WIDTH_ITEMS }),
    mixed,
    ...(caption !== undefined && { caption }),
  });

/** What is at the two ends of a line. */
export function lineEndFields(fields: PropertyFields, line: SolidLine, apply: (edit: LineEdit) => void): void {
  const ends = [
    ["headEnd", "始点"],
    ["tailEnd", "終点"],
  ] as const;
  for (const [key, name] of ends)
    fields.row(name, () => {
      const { type, width, length } = line[key];
      fields.select(key, `${name}の矢印`, LINE_ENDS, type, { picture: (end, doc) => linePreview(doc, end, key) });
      if (type !== "none")
        fields.select(
          `${key}Size`,
          `${name}の矢印の大きさ`,
          lineEndSizes.map(({ value, label }) => [value, label] as const),
          `${width}-${length}`,
          {
            picture: (value, doc) => {
              const { scaleX, scaleY } = lineEndSizes.find((size) => size.value === value)!;
              return linePreview(doc, type, key, scaleX, scaleY);
            },
          },
        );
    });
  fields.onChange(() => {
    apply((own) => {
      const next = patchLine(own, {});
      for (const [key] of ends) {
        if (fields.dirty.has(key)) next[key] = { ...next[key], type: fields.value(key) as LineEnd["type"] };
        const size = fields.dirty.has(`${key}Size`) && lineEndSizes.find(({ value }) => value === fields.value(`${key}Size`));
        if (size) next[key] = { ...next[key], width: size.width, length: size.length };
      }
      return next;
    });
  });
}
export const lineEndSummary = (line: SolidLine): string =>
  [line.headEnd, line.tailEnd].map((end) => LINE_ENDS.find(([type]) => type === end.type)![1]).join(" – ");

/** The way that a connector takes. */
export function routingField(
  fields: PropertyFields,
  line: ShapeElement,
  apply: (routing: NonNullable<ShapeElement["routing"]>) => void,
): void {
  fields.select("routing", "経路", ROUTINGS, line.routing ?? "straight", { picture: routingPicture });
  fields.onChange(() => apply(fields.value("routing") as NonNullable<ShapeElement["routing"]>));
}
