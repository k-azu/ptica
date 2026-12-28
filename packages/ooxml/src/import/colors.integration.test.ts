import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { exportPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { PptxImportError } from "./diagnostics.ts";
import { openPptxPackage } from "./index.ts";
import { Styles } from "./styles.ts";
import { NS, type XmlNode } from "./xml.ts";

const node = (name: string, attributes: Record<string, string> = {}, children: XmlNode[] = []): XmlNode => ({
  name,
  attributes,
  children,
  namespace: NS.drawing,
});
async function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const pkg = openPptxPackage((await exportPptx(deck)).data),
    part = pkg.slides[0]!.part;
  return { pkg, styles: new Styles(pkg, part, pkg.readSlide(part), pkg.diagnostics.reporter({ part })) };
}
const color = (hex: string, transforms: [string, string][]) =>
  node("solidFill", {}, [
    node(
      "srgbClr",
      { val: hex },
      transforms.map(([name, val]) => node(name, { val })),
    ),
  ]);

it.each([
  [
    "FF0000",
    [
      ["tint", "50000"],
      ["shade", "50000"],
    ],
    "BC8989",
  ],
  ["FF0000", [["lumMod", "50000"]], "800000"],
  [
    "FF0000",
    [
      ["lumMod", "50000"],
      ["lumOff", "50000"],
    ],
    "FF8080",
  ],
  [
    "404040",
    [
      ["lumMod", "50000"],
      ["lumOff", "25000"],
    ],
    "606060",
  ],
  [
    "404040",
    [
      ["lumOff", "25000"],
      ["lumMod", "50000"],
    ],
    "404040",
  ],
  ["FF0000", [["satMod", "0"]], "808080"],
  ["FF0000", [["satOff", "-50000"]], "BF4040"],
  [
    "0000FF",
    [
      ["sat", "0"],
      ["sat", "100000"],
    ],
    "0000FF",
  ],
  [
    "FF0000",
    [
      ["lum", "100000"],
      ["lum", "50000"],
    ],
    "FF0000",
  ],
  ["FF0000", [["lumMod", "50%"]], "800000"],
  ["00FF00", [["lumMod", "50000"]], "008000"],
  ["0000FF", [["lumMod", "50000"]], "000080"],
  ["FFFF00", [["lumMod", "50000"]], "808000"],
  ["00FFFF", [["lumMod", "50000"]], "008080"],
  ["FF00FF", [["lumMod", "50000"]], "800080"],
  [
    "FF0000",
    [
      ["lumMod", "50000"],
      ["shade", "50000"],
      ["lumOff", "25000"],
    ],
    "DB0000",
  ],
] as [string, [string, string][], string][])("色%sの変換%sを%sへ解決する", async (hex, transforms, expected) => {
  const { styles, pkg } = await setup();
  expect(styles.color(color(hex, transforms))).toEqual({ kind: "rgb", value: expected });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("透明度は順序を保って変換し、各段階で範囲へ収める", async () => {
  const { styles } = await setup();
  expect(
    styles.color(
      color("123456", [
        ["alpha", "60000"],
        ["alphaMod", "50000"],
        ["alphaOff", "10000"],
      ]),
    ),
  ).toEqual({ kind: "rgb", value: "123456", alpha: 40000 });
  expect(
    styles.color(
      color("123456", [
        ["alphaMod", "200000"],
        ["alphaOff", "-25000"],
      ]),
    ),
  ).toEqual({ kind: "rgb", value: "123456", alpha: 75000 });
});

it.each(["NaN", "Infinity", "50x", "1e5", `${"9".repeat(400)}%`])("既知の変換の不正値%sを拒否する", async (value) => {
  const { styles } = await setup();
  expect(() => styles.color(color("123456", [["lumMod", value]]))).toThrow(PptxImportError);
});

it("スタイル行列のphClrは参照色の透明度も引き継ぐ", async () => {
  const { styles } = await setup();
  expect(
    styles.color(node("solidFill", {}, [node("schemeClr", { val: "phClr" }, [node("alphaMod", { val: "50000" })])]), "000000", {
      kind: "rgb",
      value: "123456",
      alpha: 40000,
    }),
  ).toEqual({ kind: "rgb", value: "123456", alpha: 20000 });
});

it("未知の変換と別名前空間の同名要素は診断し、既知の変換へ混入させない", async () => {
  const { styles, pkg } = await setup();
  const input = node("solidFill", {}, [
    node("srgbClr", { val: "123456" }, [
      { ...node("alpha", { val: "0" }), namespace: "urn:unknown" },
      node("future", { val: "future-value" }),
    ]),
  ]);
  expect(styles.color(input)).toEqual({ kind: "rgb", value: "123456" });
  expect(pkg.diagnostics.items).toMatchObject([{ code: "unsupported-color-transform", count: 2 }]);
});

it.each([
  ["FF0000", [["hue", "7200000"]], "00FF00"],
  ["FF0000", [["hueOff", "14400000"]], "0000FF"],
  ["0000FF", [["hueMod", "50000"]], "00FF00"],
  ["FF0000", [["comp", ""]], "00FFFF"],
  ["0E2841", [["inv", ""]], "FFFDF9"],
  ["E97132", [["inv", ""]], "77ECFB"],
  ["FF0000", [["gray", ""]], "363636"],
  ["808080", [["invGamma", ""]], "373737"],
  ["373737", [["gamma", ""]], "808080"],
  ["FF0000", [["greenOff", "50000"]], "FFBC00"],
  ["FF8000", [["redMod", "0"]], "008000"],
  ["000000", [["blue", "100000"]], "0000FF"],
] as [string, [string, string][], string][])("resolves %s with the transforms %s to %s", async (hex, transforms, expected) => {
  const { styles, pkg } = await setup();
  const input = node("solidFill", {}, [
    node(
      "srgbClr",
      { val: hex },
      transforms.map(([name, val]) => node(name, val ? { val } : {})),
    ),
  ]);
  expect(styles.color(input)).toEqual({ kind: "rgb", value: expected });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("テーマ色の色相・反転の変換は、テーマとの結び付きを保ったまま持つ", async () => {
  const { styles } = await setup();
  const input = node("solidFill", {}, [node("schemeClr", { val: "accent1" }, [node("hueOff", { val: "600000" }), node("inv")])]);
  expect(styles.color(input)).toEqual({
    kind: "theme",
    value: "accent1",
    transforms: [
      { kind: "hueOff", value: 600000 },
      { kind: "inv", value: 0 },
    ],
  });
});

it.each([
  [node("prstClr", { val: "dkSlateGray" }), "2F4F4F"],
  [node("prstClr", { val: "medSeaGreen" }), "3CB371"],
  [node("prstClr", { val: "ltGoldenrodYellow" }), "FAFAD2"],
  [node("prstClr", { val: "red" }, [node("lumMod", { val: "50000" })]), "800000"],
  [node("hslClr", { hue: "0", sat: "100000", lum: "50000" }), "FF0000"],
  [node("hslClr", { hue: "7200000", sat: "100%", lum: "25%" }), "008000"],
  [node("scrgbClr", { r: "100000", g: "50000", b: "0" }), "FFBC00"],
  [node("sysClr", { val: "window" }), "FFFFFF"],
  [node("sysClr", { val: "windowText", lastClr: "123456" }), "123456"],
])("色の指定%oを%sへ解決する", async (spec, expected) => {
  const { styles, pkg } = await setup();
  expect(styles.color(node("solidFill", {}, [spec]))).toEqual({ kind: "rgb", value: expected });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("未知の名前付きの色は既定色にして診断する", async () => {
  const { styles, pkg } = await setup();
  expect(styles.color(node("solidFill", {}, [node("prstClr", { val: "unknownColor" })]), "112233")).toEqual({
    kind: "rgb",
    value: "112233",
  });
  expect(pkg.diagnostics.items).toMatchObject([{ code: "unsupported-color" }]);
});
