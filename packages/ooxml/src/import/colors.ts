import { type Color, type ColorTransform, transformRgb, VALUELESS_COLOR_TRANSFORMS } from "@ptica/core/engine";
import { nodes, number, percentage } from "./helpers.ts";
import { NS, type XmlNode } from "./xml.ts";

const supported = new Set<string>([
  "tint",
  "shade",
  "lum",
  "lumMod",
  "lumOff",
  "sat",
  "satMod",
  "satOff",
  "hue",
  "hueMod",
  "hueOff",
  "red",
  "redMod",
  "redOff",
  "green",
  "greenMod",
  "greenOff",
  "blue",
  "blueMod",
  "blueOff",
  ...VALUELESS_COLOR_TRANSFORMS,
]);
const clamp = (value: number) => Math.max(0, Math.min(100000, value));

export function transformColor(value: string, alpha: number, node: XmlNode, part: string, unsupported: () => void, base?: Color): Color {
  const transforms: ColorTransform[] = [...(base?.transforms ?? [])];
  for (const transform of nodes(node)) {
    const name = transform.name;
    if (transform.namespace !== NS.drawing || (!supported.has(name) && !["alpha", "alphaMod", "alphaOff"].includes(name))) {
      unsupported();
      continue;
    }
    // hue・hueOff は角度（1/60000度）、値を持たない変換は0、それ以外は百分率。
    const value = VALUELESS_COLOR_TRANSFORMS.has(name as ColorTransform["kind"])
      ? 0
      : name === "hue" || name === "hueOff"
        ? number(transform.attributes.val, 0, part)
        : Math.round(percentage(transform.attributes.val, part) * 100000);
    if (name.startsWith("alpha")) alpha = clamp(name === "alpha" ? value : name === "alphaMod" ? (alpha * value) / 100000 : alpha + value);
    else if (transforms.length < 64) transforms.push({ kind: name as ColorTransform["kind"], value });
    else unsupported();
  }
  return {
    ...(base?.kind === "theme"
      ? { kind: "theme" as const, value: base.value, ...(transforms.length ? { transforms } : {}) }
      : { kind: "rgb" as const, value: transformRgb(value, transforms) }),
    ...(Math.round(alpha) === 100000 ? {} : { alpha: Math.round(alpha) }),
  };
}

// DrawingMLの名前付きの色（ST_PresetColorVal）はCSSの色名と同じ値。dk・lt・med は dark・light・medium の略記。
const CSS_COLORS =
  "aliceblue F0F8FF antiquewhite FAEBD7 aqua 00FFFF aquamarine 7FFFD4 azure F0FFFF beige F5F5DC bisque FFE4C4 black 000000 " +
  "blanchedalmond FFEBCD blue 0000FF blueviolet 8A2BE2 brown A52A2A burlywood DEB887 cadetblue 5F9EA0 chartreuse 7FFF00 " +
  "chocolate D2691E coral FF7F50 cornflowerblue 6495ED cornsilk FFF8DC crimson DC143C cyan 00FFFF darkblue 00008B darkcyan 008B8B " +
  "darkgoldenrod B8860B darkgray A9A9A9 darkgrey A9A9A9 darkgreen 006400 darkkhaki BDB76B darkmagenta 8B008B darkolivegreen 556B2F " +
  "darkorange FF8C00 darkorchid 9932CC darkred 8B0000 darksalmon E9967A darkseagreen 8FBC8F darkslateblue 483D8B " +
  "darkslategray 2F4F4F darkslategrey 2F4F4F darkturquoise 00CED1 darkviolet 9400D3 deeppink FF1493 deepskyblue 00BFFF " +
  "dimgray 696969 dimgrey 696969 dodgerblue 1E90FF firebrick B22222 floralwhite FFFAF0 forestgreen 228B22 fuchsia FF00FF " +
  "gainsboro DCDCDC ghostwhite F8F8FF gold FFD700 goldenrod DAA520 gray 808080 grey 808080 green 008000 greenyellow ADFF2F " +
  "honeydew F0FFF0 hotpink FF69B4 indianred CD5C5C indigo 4B0082 ivory FFFFF0 khaki F0E68C lavender E6E6FA lavenderblush FFF0F5 " +
  "lawngreen 7CFC00 lemonchiffon FFFACD lightblue ADD8E6 lightcoral F08080 lightcyan E0FFFF lightgoldenrodyellow FAFAD2 " +
  "lightgray D3D3D3 lightgrey D3D3D3 lightgreen 90EE90 lightpink FFB6C1 lightsalmon FFA07A lightseagreen 20B2AA " +
  "lightskyblue 87CEFA lightslategray 778899 lightslategrey 778899 lightsteelblue B0C4DE lightyellow FFFFE0 lime 00FF00 " +
  "limegreen 32CD32 linen FAF0E6 magenta FF00FF maroon 800000 mediumaquamarine 66CDAA mediumblue 0000CD mediumorchid BA55D3 " +
  "mediumpurple 9370DB mediumseagreen 3CB371 mediumslateblue 7B68EE mediumspringgreen 00FA9A mediumturquoise 48D1CC " +
  "mediumvioletred C71585 midnightblue 191970 mintcream F5FFFA mistyrose FFE4E1 moccasin FFE4B5 navajowhite FFDEAD navy 000080 " +
  "oldlace FDF5E6 olive 808000 olivedrab 6B8E23 orange FFA500 orangered FF4500 orchid DA70D6 palegoldenrod EEE8AA " +
  "palegreen 98FB98 paleturquoise AFEEEE palevioletred DB7093 papayawhip FFEFD5 peachpuff FFDAB9 peru CD853F pink FFC0CB " +
  "plum DDA0DD powderblue B0E0E6 purple 800080 red FF0000 rosybrown BC8F8F royalblue 4169E1 saddlebrown 8B4513 salmon FA8072 " +
  "sandybrown F4A460 seagreen 2E8B57 seashell FFF5EE sienna A0522D silver C0C0C0 skyblue 87CEEB slateblue 6A5ACD " +
  "slategray 708090 slategrey 708090 snow FFFAFA springgreen 00FF7F steelblue 4682B4 tan D2B48C teal 008080 thistle D8BFD8 " +
  "tomato FF6347 turquoise 40E0D0 violet EE82EE wheat F5DEB3 white FFFFFF whitesmoke F5F5F5 yellow FFFF00 yellowgreen 9ACD32";
const PRESET_COLORS = new Map<string, string>();
{
  const words = CSS_COLORS.split(" ");
  for (let i = 0; i < words.length; i += 2) PRESET_COLORS.set(words[i]!, words[i + 1]!);
}
export function presetColor(name: string | undefined): string | undefined {
  if (!name) return undefined;
  const key = name
    .replace(/^dk(?=[A-Z])/, "dark")
    .replace(/^lt(?=[A-Z])/, "light")
    .replace(/^med(?=[A-Z])/, "medium")
    .toLowerCase();
  return PRESET_COLORS.get(key);
}

// lastClr のないシステム色は、Windowsの既定の配色で近似する。
const SYSTEM_COLORS: Record<string, string> = {
  window: "FFFFFF",
  windowText: "000000",
  menu: "F0F0F0",
  menuText: "000000",
  btnFace: "F0F0F0",
  btnText: "000000",
  btnHighlight: "FFFFFF",
  btnShadow: "A0A0A0",
  highlight: "0078D7",
  highlightText: "FFFFFF",
  infoBk: "FFFFE1",
  infoText: "000000",
  grayText: "6D6D6D",
  "3dLight": "E3E3E3",
  "3dDkShadow": "696969",
  captionText: "000000",
  activeCaption: "99B4D1",
  inactiveCaption: "BFCDDB",
  appWorkspace: "ABABAB",
  background: "000000",
  windowFrame: "646464",
};
export function systemColor(name: string | undefined): string | undefined {
  return name === undefined ? undefined : SYSTEM_COLORS[name];
}

const hex = (rgb: readonly number[]) =>
  rgb
    .map((x) =>
      Math.round(Math.max(0, Math.min(1, x)) * 255)
        .toString(16)
        .padStart(2, "0"),
    )
    .join("")
    .toUpperCase();
const toSrgb = (value: number) => (value <= 0.0031308 ? 12.92 * value : 1.055 * value ** (1 / 2.4) - 0.055);

/** scrgbClr は線形RGBの百分率。 */
export function scrgbColor(node: XmlNode, part: string): string {
  return hex(["r", "g", "b"].map((key) => toSrgb(Math.max(0, Math.min(1, percentage(node.attributes[key] ?? "0", part))))));
}

/** hslClr の色相は1/60000度、彩度・明度は百分率。 */
export function hslColor(node: XmlNode, part: string): string {
  const h = (((number(node.attributes.hue, 0, part) / 60000 / 360) % 1) + 1) % 1;
  const s = Math.max(0, Math.min(1, percentage(node.attributes.sat ?? "0", part)));
  const l = Math.max(0, Math.min(1, percentage(node.attributes.lum ?? "0", part)));
  // 色相と彩度を保つ変換は Core の transformRgb に任せる。灰色から hue・sat・lum を順に与える。
  return transformRgb("808080", [
    { kind: "hue", value: Math.round(h * 360 * 60000) },
    { kind: "sat", value: Math.round(s * 100000) },
    { kind: "lum", value: Math.round(l * 100000) },
  ]);
}
