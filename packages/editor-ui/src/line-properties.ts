// The line of shapes and images, and the ends of lines.
import {
  applyLineEdit,
  type ConnectorKind,
  connectorKind,
  type Deck,
  EMU_PER_POINT,
  isLineGeometry,
  type Line,
  type LineEnd,
  type LinePatch,
  type Operation,
  patchLine,
  resetConnectorRoute,
  type ShapeElement,
  type SlideElement,
  sameJson,
  selectionFormat,
  setConnectorKind,
} from "@ptica/core/engine";
import { attachPaint, colorEdit, type PaintSource } from "./color-field.ts";
import { connectorPreview, dashPreview, endPreview, widthPreview } from "./line-preview.ts";
import { type ListItem, listBox } from "./list.ts";
import { type ApplyEdit, elementEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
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
const CONNECTOR_KINDS = { straight: "直線", elbow: "折れ線", curved: "曲線" } as const satisfies Record<ConnectorKind, string>;
export const dashPicture = (dash: string, doc: Document): Node => dashPreview(doc, dash as SolidLine["dash"]);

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

type Side = "headEnd" | "tailEnd";
export const LINE_SIDES = { headEnd: "始点", tailEnd: "終点" } as const satisfies Record<Side, string>;
const END_SIZES = { sm: "小", med: "中", lg: "大" } as const;
const endName = (type: LineEnd["type"]): string => LINE_ENDS.find(([own]) => own === type)![1];
/** What the sizes say of an end that is wider than it is long, or the other way round, as other programs make. */
const OWN_SIZE = "そのまま";

/** The shapes of an end of a line to choose from, with their pictures, and the size of the one that holds. */
export function lineEndChoices(host: HTMLElement, line: SolidLine, side: Side, apply: (edit: LineEdit) => void): void {
  const end = line[side];
  const change = (patch: Partial<LineEnd>) => apply((own) => (own.kind === "solid" ? { ...own, [side]: { ...own[side], ...patch } } : own));
  listBox(host, {
    label: `${LINE_SIDES[side]}の形`,
    items: LINE_ENDS.map(([type, label]) => ({ value: type, label, picture: (doc) => endPreview(doc, { ...end, type }, side) })),
    value: end.type,
    choose: (type) => change({ type: type as LineEnd["type"] }),
  });
  if (end.type === "none") return;
  const fields = new PropertyFields(host);
  const own = end.width !== end.length;
  const sizes: Record<string, string> = own ? { ...END_SIZES, own: OWN_SIZE } : END_SIZES;
  fields.row("大きさ", () => fields.segments<string>("endSize", `${LINE_SIDES[side]}の大きさ`, sizes, own ? "own" : end.width));
  fields.onChange(() => {
    const size = fields.value("endSize") as keyof typeof END_SIZES;
    change({ width: size, length: size });
  });
}
/** What is at the two ends of a line. */
export function lineEndFields(parent: HTMLElement, line: SolidLine, apply: (edit: LineEdit) => void): void {
  const fields = new PropertyFields(parent);
  for (const side of ["headEnd", "tailEnd"] as const) {
    const { type, width, length } = line[side];
    const size = width === length ? END_SIZES[width] : OWN_SIZE;
    fields.popover(
      side,
      LINE_SIDES[side],
      type === "none" ? endName(type) : `${endName(type)}　${size}`,
      (host) => lineEndChoices(host, line, side, apply),
      { picture: endPreview(parent.ownerDocument, line[side], side) },
    );
  }
}
export const lineEndSummary = (line: SolidLine): string => [line.headEnd, line.tailEnd].map((end) => endName(end.type)).join(" – ");

/** Whether an element is a line that can take another way between its ends. */
export const isConnector = (element: SlideElement | undefined): element is ShapeElement =>
  element?.type === "shape" && isLineGeometry(element.geometry) && !element.text;
export const routeName = (line: ShapeElement): string => CONNECTOR_KINDS[connectorKind(line)];
/** The ways that a line can take, with their pictures, and the way back from the bends that a person moved. */
export function routeChoices(host: HTMLElement, deck: Deck, line: ShapeElement, apply: ApplyEdit): void {
  const kind = connectorKind(line);
  listBox(host, {
    label: "経路",
    items: Object.entries(CONNECTOR_KINDS).map(([value, label]) => ({
      value,
      label,
      picture: (doc) => connectorPreview(doc, value as ConnectorKind),
    })),
    value: kind,
    choose: (value) =>
      apply(
        elementEdit(line.id, "shape", (own, deck) => setConnectorKind(deck, own, value as ConnectorKind)),
        "線の変更",
      ),
  });
  const label = "自動の通り道に戻す";
  const reset = new PropertyFields(host).link(label, () =>
    apply(
      elementEdit(line.id, "shape", (own, deck) => resetConnectorRoute(own, deck)),
      label,
    ),
  );
  const reason =
    kind === "straight" ? "直線には曲がりがありません" : resetConnectorRoute(line, deck).length ? undefined : "すでに自動の通り道です";
  reset.disabled = reason !== undefined;
  if (reason) reset.title = `${label}（${reason}）`;
}
export function routeField(fields: PropertyFields, deck: Deck, line: ShapeElement, apply: ApplyEdit): void {
  fields.popover("route", "経路", routeName(line), (host) => routeChoices(host, deck, line, apply), {
    picture: connectorPreview(fields.parent.ownerDocument, connectorKind(line)),
  });
}
