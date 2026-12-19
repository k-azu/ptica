// LLM向けの書式の単位（pt・%）と、文書の単位（EMU・1/100pt・1/1000%）の変換。
// 同じ名前のまま単位だけを変えると古い値が通ってしまうため、単位の違う項目は名前も変える。
import { Bullet, Color, FormatText, type Operation, type Paragraph, points, SetParagraphProps, type TableCell } from "@ptica/core/engine";
import { TableCell as TableCellSchema } from "@ptica/core/schema";
import { type Static, type TProperties, Type } from "typebox";
import { ContentColor, contentColor, textPlacement, textPlacementProps } from "./content-format.ts";
import { editError } from "./tool-error.ts";

const strict = <T extends TProperties>(properties: T) => Type.Object(properties, { additionalProperties: false });
const pt = (minimum: number, maximum: number) => Type.Number({ minimum, maximum, description: "pt" });
const percent = (minimum: number, maximum: number) => Type.Number({ minimum, maximum, description: "%" });
export const Rotation = Type.Number({ description: "Clockwise rotation in degrees. Use 0 to reset rotation." });
const hundredths = (value: number) => Math.round(value * 100);
const thousandths = (value: number) => Math.round(value * 1000);

const styleProperties = FormatText.properties.style.properties;
const { size: _size, kerning: _kerning, characterSpacing: _spacing, baseline: _baseline, ...sameStyle } = styleProperties;
export const TextStyleInput = strict({
  ...sameStyle,
  color: Type.Optional(ContentColor),
  fontSize: Type.Optional(pt(1, 4000)),
  kerningPt: Type.Optional(pt(0, 4000)),
  characterSpacingPt: Type.Optional(pt(-4000, 4000)),
  baselinePercent: Type.Optional(percent(-100, 100)),
});
export function textStyleInput(input: Static<typeof TextStyleInput>): Extract<Operation, { type: "formatText" }>["style"] {
  const { fontSize, kerningPt, characterSpacingPt, baselinePercent, color, ...rest } = input;
  return {
    ...rest,
    ...(color !== undefined ? { color: contentColor(color) } : {}),
    ...(fontSize !== undefined ? { size: hundredths(fontSize) } : {}),
    ...(kerningPt !== undefined ? { kerning: hundredths(kerningPt) } : {}),
    ...(characterSpacingPt !== undefined ? { characterSpacing: hundredths(characterSpacingPt) } : {}),
    ...(baselinePercent !== undefined ? { baseline: thousandths(baselinePercent) } : {}),
  };
}

const SpacingInput = Type.Union(
  [strict({ pt: Type.Number({ minimum: 0, maximum: 1584 }) }), strict({ percent: Type.Number({ minimum: 0, maximum: 13200 }) })],
  {
    description: "Use {pt:24} for fixed spacing or {percent:120} for a percentage of character height.",
  },
);
const bulletSize = { sizePercent: Type.Optional(percent(25, 400)), sizePt: Type.Optional(pt(1, 4000)) };
const [BulletNone, BulletChar, BulletNumber, BulletImage] = Bullet.anyOf;
const { size: _c, sizePoints: _cp, ...charBullet } = BulletChar.properties;
const { size: _n, sizePoints: _np, ...numberBullet } = BulletNumber.properties;
const { size: _i, sizePoints: _ip, ...imageBullet } = BulletImage.properties;
const BulletInput = Type.Union([
  BulletNone,
  strict({ ...charBullet, ...bulletSize }),
  strict({ ...numberBullet, ...bulletSize }),
  strict({ ...imageBullet, ...bulletSize }),
]);
const paragraphProperties = SetParagraphProps.properties.props.properties;
export const ParagraphStyleInput = strict({
  align: paragraphProperties.align,
  level: paragraphProperties.level,
  latinLineBreak: paragraphProperties.latinLineBreak,
  marginLeftPt: Type.Optional(pt(0, 4032)),
  indentPt: Type.Optional(
    Type.Number({ minimum: -4032, maximum: 4032, description: "Points. Use a negative value for a hanging indent." }),
  ),
  lineSpacing: Type.Optional(SpacingInput),
  spaceBefore: Type.Optional(SpacingInput),
  spaceAfter: Type.Optional(SpacingInput),
  bullet: Type.Optional(BulletInput),
  tabs: Type.Optional(
    Type.Union([
      Type.Array(
        strict({
          positionPt: pt(0, 4032),
          align: Type.Union(["left", "center", "right", "decimal"].map((v) => Type.Literal(v as "left"))),
        }),
        {
          maxItems: 32,
        },
      ),
      Type.Null(),
    ]),
  ),
  defaultTabSizePt: Type.Optional(Type.Union([pt(0.01, 4032), Type.Null()])),
});
const spacing = (input: Static<typeof SpacingInput>): Paragraph["lineSpacing"] =>
  "pt" in input ? { kind: "points", value: hundredths(input.pt) } : { kind: "percent", value: thousandths(input.percent) };
function bullet(input: Static<typeof BulletInput>): Paragraph["bullet"] {
  if (input.kind === "none") return input;
  const { sizePercent, sizePt, ...rest } = input;
  return {
    ...rest,
    ...(sizePercent !== undefined ? { size: thousandths(sizePercent) } : input.kind === "number" ? {} : { size: 100000 }),
    ...(sizePt !== undefined ? { sizePoints: hundredths(sizePt) } : {}),
  } as Paragraph["bullet"];
}
export function paragraphStyleInput(
  input: Static<typeof ParagraphStyleInput>,
): Omit<Extract<Operation, { type: "setParagraphProps" }>["props"], "endStyle"> {
  const { align, level, latinLineBreak } = input;
  const props: Omit<Extract<Operation, { type: "setParagraphProps" }>["props"], "endStyle"> = {
    ...(align !== undefined ? { align } : {}),
    ...(level !== undefined ? { level } : {}),
    ...(latinLineBreak !== undefined ? { latinLineBreak } : {}),
  };
  if (input.marginLeftPt !== undefined) props.marginLeft = points(input.marginLeftPt);
  if (input.indentPt !== undefined) props.indent = points(input.indentPt);
  for (const key of ["lineSpacing", "spaceBefore", "spaceAfter"] as const) if (input[key] !== undefined) props[key] = spacing(input[key]);
  if (input.bullet !== undefined) props.bullet = bullet(input.bullet);
  if (input.tabs !== undefined)
    props.tabs = input.tabs === null ? null : input.tabs.map(({ positionPt, align }) => ({ position: points(positionPt), align }));
  if (input.defaultTabSizePt !== undefined) props.defaultTabSize = input.defaultTabSizePt === null ? null : points(input.defaultTabSizePt);
  return props;
}

const BorderInput = Type.Union([
  strict({ kind: Type.Literal("none") }),
  strict({
    kind: Type.Literal("solid"),
    color: Type.Union([Color, ContentColor]),
    widthPt: pt(0, 1584),
    dash: Type.Union([Type.Literal("solid"), Type.Literal("dash"), Type.Literal("sysDot")]),
  }),
]);
export const TableCellInput = strict({
  fill: Type.Optional(
    Type.Union([...TableCellSchema.properties.fill.anyOf, strict({ kind: Type.Literal("solid"), color: ContentColor })], {
      description: 'Use {kind:"solid",color:"accent1"} for a solid fill.',
    }),
  ),
  ...textPlacement,
  borders: Type.Optional(
    Type.Object(
      {
        left: Type.Optional(BorderInput),
        top: Type.Optional(BorderInput),
        right: Type.Optional(BorderInput),
        bottom: Type.Optional(BorderInput),
      },
      { additionalProperties: false, minProperties: 1, description: "Omitted sides retain their values." },
    ),
  ),
});
export function tableCellInput(
  input: Static<typeof TableCellInput>,
  previous: TableCell["borders"],
): Partial<Pick<TableCell, "fill" | "borders">> {
  const border = (value: Static<typeof BorderInput>): TableCell["borders"]["left"] => {
    if (value.kind === "none") return value;
    const { widthPt, color, ...rest } = value;
    return { ...rest, color: contentColor(color), width: points(widthPt) };
  };
  const borders = { ...previous };
  for (const side of ["left", "top", "right", "bottom"] as const) {
    const value = input.borders?.[side];
    if (value) borders[side] = border(value);
  }
  const fill = input.fill?.kind === "solid" ? { ...input.fill, color: contentColor(input.fill.color) } : input.fill;
  return { ...(fill !== undefined ? { fill } : {}), ...(input.borders ? { borders } : {}) };
}
/** セルの縦揃え・余白。セル全体を置き換えず、本文の枠だけを変える。 */
export function tableCellText(
  input: Static<typeof TableCellInput>,
  previous: TableCell["text"]["insets"],
): Extract<Operation, { type: "setTextBodyProps" }>["props"] {
  return textPlacementProps(input, previous);
}

/** 表の行高・列幅（pt）。文書の最小の長さに満たない値は0になるので拒否する。 */
export function axisSize(value: number): number {
  const size = points(value);
  if (size < 1) throw editError("invalid-size", "Row height or column width is too small.");
  return size;
}
