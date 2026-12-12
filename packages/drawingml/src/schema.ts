import Type, { type Static } from "typebox";
import { strictObject as object } from "./strict.ts";
import { xmlText } from "./xml-text.ts";

/** 割合。Thousandths of a percent (100000 = 100%)。 */
export const percent = (minimum: number, maximum: number) =>
  Type.Integer({ minimum, maximum, description: "Thousandths of a percent (100000 = 100%)" });

export const ThemeColorName = Type.Union([
  Type.Literal("dk1"),
  Type.Literal("lt1"),
  Type.Literal("dk2"),
  Type.Literal("lt2"),
  Type.Literal("accent1"),
  Type.Literal("accent2"),
  Type.Literal("accent3"),
  Type.Literal("accent4"),
  Type.Literal("accent5"),
  Type.Literal("accent6"),
  Type.Literal("hlink"),
  Type.Literal("folHlink"),
]);

const Rgb = Type.String({ pattern: "^[0-9A-F]{6}$", description: "Six uppercase hexadecimal digits, e.g. FF8800" });
/** 不透明度。省略時は 100%。 */
const alpha = Type.Optional(percent(0, 100000));

/** OOXML の色変換。順序に意味があるため配列で保持する。 */
export const ColorTransform = object({
  kind: Type.Union([
    Type.Literal("tint"),
    Type.Literal("shade"),
    Type.Literal("lum"),
    Type.Literal("lumMod"),
    Type.Literal("lumOff"),
    Type.Literal("sat"),
    Type.Literal("satMod"),
    Type.Literal("satOff"),
    Type.Literal("hue"),
    Type.Literal("hueMod"),
    Type.Literal("hueOff"),
    Type.Literal("comp"),
    Type.Literal("inv"),
    Type.Literal("gray"),
    Type.Literal("gamma"),
    Type.Literal("invGamma"),
    Type.Literal("red"),
    Type.Literal("redMod"),
    Type.Literal("redOff"),
    Type.Literal("green"),
    Type.Literal("greenMod"),
    Type.Literal("greenOff"),
    Type.Literal("blue"),
    Type.Literal("blueMod"),
    Type.Literal("blueOff"),
  ]),
  /** hue・hueOff は1/60000度、それ以外は1/1000%。値を持たない comp・inv・gray・gamma・invGamma は0。 */
  value: percent(-2147483648, 2147483647),
});
const transforms = Type.Optional(Type.Array(ColorTransform, { maxItems: 64 }));

export const Color = Type.Union([
  object({ kind: Type.Literal("rgb"), value: Rgb, alpha, transforms }),
  object({ kind: Type.Literal("theme"), value: ThemeColorName, alpha, transforms }),
]);

const ThemeFonts = object({ latin: xmlText({ minLength: 1 }), eastAsian: xmlText({ minLength: 1 }) });

export const Theme = object({
  name: xmlText(),
  colors: object({
    dk1: Rgb,
    lt1: Rgb,
    dk2: Rgb,
    lt2: Rgb,
    accent1: Rgb,
    accent2: Rgb,
    accent3: Rgb,
    accent4: Rgb,
    accent5: Rgb,
    accent6: Rgb,
    hlink: Rgb,
    folHlink: Rgb,
  }),
  fonts: object({ major: ThemeFonts, minor: ThemeFonts }),
});

export type Color = Static<typeof Color>;
export type Theme = Static<typeof Theme>;
export type ColorTransform = Static<typeof ColorTransform>;
export type ThemeColorName = Static<typeof ThemeColorName>;
