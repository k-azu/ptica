import { type Fill, type ShapeElement, type TableElement, validateDeck } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { gradientDeck } from "../examples/gradient-deck.ts";
import { openPptxPackage } from "./import/index.ts";
import { importLimits } from "./import/limits.ts";
import { Styles } from "./import/styles.ts";
import { NS, readXml } from "./import/xml.ts";

it("線形グラデーションの図形・背景・セルを決定的に出力し再編集できる", async () => {
  const deck = gradientDeck();
  const before = structuredClone(deck);
  const saved = loadDocument(officeSdk.saveDocument(deck, {}));
  expect(saved.deck).toEqual(deck);
  const result = await exportPptx(deck);
  expect(result.diagnostics).toEqual([]);
  expect((await exportPptx(deck)).data).toEqual(result.data);
  const imported = importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  expect(validateDeck(imported.deck)).toEqual([]);
  const slide = imported.deck.slides[0]!;
  expect(slide.background).toEqual(deck.slides[0]!.background);
  for (let i = 0; i < 4; i++) {
    const shape = slide.elements[i] as ShapeElement;
    const source = deck.slides[0]!.elements[i] as ShapeElement;
    expect(shape.fill).toEqual(source.fill);
    expect(shape.frame).toEqual(source.frame);
  }
  expect((slide.elements[4] as TableElement).cells[0]!.fill).toEqual((deck.slides[0]!.elements[4] as TableElement).cells[0]!.fill);
  expect((importPptx((await exportPptx(imported.deck)).data).deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual(
    (slide.elements[0] as ShapeElement).fill,
  );
  expect(deck).toEqual(before);
});

const stops =
  '<a:gsLst><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="0"><a:schemeClr val="accent1"><a:alpha val="25000"/></a:schemeClr></a:gs><a:gs pos="35%"><a:srgbClr val="FF0000"/></a:gs></a:gsLst>';
async function setup(xml: string) {
  const pkg = openPptxPackage((await exportPptx(gradientDeck())).data);
  const part = pkg.slides[0]!.part;
  const styles = new Styles(pkg, part, pkg.readSlide(part), pkg.diagnostics.reporter({ part }));
  const node = readXml(strToU8(`<a:spPr xmlns:a="${NS.drawing}">${xml}</a:spPr>`), part, {
    limits: importLimits({}),
    diagnostics: pkg.diagnostics,
    nodes: 0,
  });
  return { pkg, styles, node };
}

it("外部XMLの位置順・百分率・透明度・省略値を解決する", async () => {
  const { styles, node, pkg } = await setup(`<a:gradFill>${stops}<a:lin/></a:gradFill>`);
  expect(styles.fill(node)).toEqual({
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1", alpha: 25000 } },
      { position: 35000, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
  });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("固定方向は保持し、未対応の描画を診断する", async () => {
  const { styles, node, pkg } = await setup(`<a:gradFill rotWithShape="0">${stops}<a:lin ang="5400000"/></a:gradFill>`);
  expect(styles.fill(node)).toMatchObject({ kind: "gradient", rotWithShape: false });
  expect(pkg.diagnostics.items.map((d) => d.code)).toContain("approximated-gradient");
});

it.each(["none", "x", "y", "xy"] as const)("外部XMLの基準矩形と反転%sを保持しネイティブに再出力する", async (flip) => {
  const { styles, node, pkg } = await setup(
    `<a:gradFill flip="${flip}">${stops}<a:lin/><a:tileRect l="-10%" t="20000" r="-100000" b="-100000"/></a:gradFill>`,
  );
  const fill = styles.fill(node);
  expect(fill).toMatchObject({ kind: "gradient", tileRect: { left: -10000, top: 20000, right: -100000, bottom: -100000 } });
  if (flip !== "none") expect(fill).toHaveProperty("flip", flip);
  expect(pkg.diagnostics.items).toEqual([]);
  const deck = gradientDeck();
  (deck.slides[0]!.elements[0] as ShapeElement).fill = fill;
  expect(validateDeck(deck)).toEqual([]);
  expect(loadDocument(officeSdk.saveDocument(deck, {})).deck).toEqual(deck);
  const xml = String(new Map((await exportPptxParts(deck)).data).get("ppt/slides/slide1.xml"));
  expect(xml).toContain('<a:tileRect l="-10000" t="20000" r="-100000" b="-100000"/>');
  if (flip !== "none") expect(xml).toContain(`flip="${flip}"`);
  const result = await exportPptx(deck);
  expect((await exportPptx(deck)).data).toEqual(result.data);
  expect((importPptx(result.data).deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual(fill);
});

it("退化した基準矩形は保持して描画の近似を診断する", async () => {
  const { styles, node, pkg } = await setup(`<a:gradFill>${stops}<a:lin/><a:tileRect l="100000"/></a:gradFill>`);
  expect(styles.fill(node)).toMatchObject({ tileRect: { left: 100000, right: 0, top: 0, bottom: 0 } });
  expect(pkg.diagnostics.items.map((d) => d.code)).toContain("approximated-gradient");
});

it.each(["circle", "rect", "shape"])("焦点から広がる種類 %s を取り込む", async (kind) => {
  const { styles, node, pkg } = await setup(`<a:gradFill>${stops}<a:path path="${kind}"/></a:gradFill>`);
  expect(styles.fill(node)).toMatchObject({ kind: "gradient", path: { kind } });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("省略したグラデーションの値を参照元またはDrawingML既定値から解決する", async () => {
  const { styles, node, pkg } = await setup('<a:gradFill><a:lin scaled="0"/></a:gradFill>');
  const inherited: Fill = {
    kind: "gradient",
    angle: 2700000,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "theme", value: "accent1" } },
      { position: 100000, color: { kind: "theme", value: "accent2" } },
    ],
  };
  expect(styles.fill(node, inherited)).toEqual({ ...inherited, scaled: false });
  expect(styles.fill(node)).toEqual({
    kind: "gradient",
    angle: 0,
    scaled: false,
    stops: [
      { position: 0, color: { kind: "rgb", value: "000000" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
  });
  expect(pkg.diagnostics.items).toEqual([]);
});

it("線のグラデーションを黙って失わない", async () => {
  const { styles, node, pkg } = await setup(`<a:gradFill>${stops}<a:lin/></a:gradFill>`);
  expect(styles.line(node)).toMatchObject({ kind: "solid", color: { kind: "theme", value: "accent1", alpha: 25000 } });
  expect(pkg.diagnostics.items.map((d) => d.code)).toContain("unsupported-line-fill");
});

it("不正な位置・角度や分岐点数を文書検証で拒否する", () => {
  for (const patch of [
    { angle: 21600000 },
    { angle: -1 },
    { stops: [] },
    {
      stops: [
        { position: -1, color: { kind: "rgb", value: "FFFFFF" } },
        { position: 100001, color: { kind: "rgb", value: "000000" } },
      ],
    },
  ]) {
    const deck = gradientDeck();
    const shape = deck.slides[0]!.elements[0] as ShapeElement;
    shape.fill = { ...shape.fill, ...patch } as Fill;
    expect(validateDeck(deck).some((d) => d.severity === "error")).toBe(true);
  }
});

it("テーマの塗り参照を線形グラデーションとして取り込む", async () => {
  const parts = Object.fromEntries((await exportPptxParts(gradientDeck())).data);
  parts["ppt/theme/theme1.xml"] = (parts["ppt/theme/theme1.xml"] as string).replace(
    /(<a:fillStyleLst>)<a:solidFill>.*?<\/a:solidFill>/,
    `$1<a:gradFill>${stops.replace('val="accent1"', 'val="phClr"')}<a:lin ang="2700000" scaled="1"/></a:gradFill>`,
  );
  // 直接指定を外し、通常図形のスタイル参照を付ける。
  parts["ppt/slides/slide1.xml"] = (parts["ppt/slides/slide1.xml"] as string)
    .replace(/(<p:sp>.*?)<a:gradFill[^>]*>.*?<\/a:gradFill>/, "$1")
    .replace("</p:spPr>", '</p:spPr><p:style><a:fillRef idx="1"><a:srgbClr val="FF0000"/></a:fillRef></p:style>');
  const bytes = zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  const result = importPptx(bytes);
  expect(result.diagnostics).toEqual([]);
  expect((result.deck.slides[0]!.elements[0] as ShapeElement).fill).toMatchObject({
    kind: "gradient",
    angle: 2700000,
    scaled: true,
    stops: [
      { position: 0, color: { kind: "rgb", value: "FF0000", alpha: 25000 } },
      { position: 35000, color: { kind: "rgb", value: "FF0000" } },
      { position: 100000, color: { kind: "rgb", value: "FFFFFF" } },
    ],
  });
});
