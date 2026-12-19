import { type ShapeElement, type TableElement, validateDeck } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { fillDeck } from "../examples/fill-deck.ts";

it("色変換・焦点から広がるグラデーション・柄を決定的に出力し、取り込みで同じ値に戻す", async () => {
  const deck = fillDeck();
  const before = structuredClone(deck);
  expect(validateDeck(deck)).toEqual([]);
  expect(loadDocument(officeSdk.saveDocument(deck, {})).deck).toEqual(deck);
  const result = await exportPptx(deck);
  expect(result.diagnostics).toEqual([]);
  expect((await exportPptx(deck)).data).toEqual(result.data);
  const imported = importPptx(result.data);
  expect(imported.diagnostics).toEqual([]);
  expect(validateDeck(imported.deck)).toEqual([]);
  const slide = imported.deck.slides[0]!;
  expect(slide.background).toEqual(deck.slides[0]!.background);
  const source = deck.slides[0]!.elements;
  for (const [i, element] of slide.elements.entries()) {
    if (element.type === "table") expect(element.cells.map((c) => c.fill)).toEqual((source[i] as TableElement).cells.map((c) => c.fill));
    else expect((element as ShapeElement).fill).toEqual((source[i] as ShapeElement).fill);
  }
  expect(deck).toEqual(before);
});

it("値を持たない色変換は属性のない要素として書く", async () => {
  const xml = String(new Map((await exportPptxParts(fillDeck())).data).get("ppt/slides/slide1.xml"));
  expect(xml).toContain('<a:schemeClr val="accent2"><a:comp/></a:schemeClr>');
  expect(xml).toContain('<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>');
  expect(xml).toContain(
    '<a:pattFill prst="smCheck"><a:fgClr><a:srgbClr val="C00000"></a:srgbClr></a:fgClr><a:bgClr><a:schemeClr val="bg2"></a:schemeClr></a:bgClr></a:pattFill>',
  );
});

async function slideWith(spPr: string) {
  const parts = new Map((await exportPptxParts(fillDeck())).data);
  const xml = String(parts.get("ppt/slides/slide1.xml")).replace(
    /(<p:sp>.*?<p:spPr>.*?<a:prstGeom[^>]*>.*?<\/a:prstGeom>)<a:solidFill>.*?<\/a:solidFill>/,
    `$1${spPr}`,
  );
  parts.set("ppt/slides/slide1.xml", xml);
  return importPptx(zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v]))));
}

it("柄の色の省略は前景を黒・背景を白にし、未知の柄は前景の単色にして診断する", async () => {
  const omitted = await slideWith('<a:pattFill prst="dkHorz"/>');
  expect((omitted.deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual({
    kind: "pattern",
    preset: "dkHorz",
    foreground: { kind: "rgb", value: "000000" },
    background: { kind: "rgb", value: "FFFFFF" },
  });
  const unknown = await slideWith('<a:pattFill prst="future"><a:fgClr><a:srgbClr val="123456"/></a:fgClr></a:pattFill>');
  expect((unknown.deck.slides[0]!.elements[0] as ShapeElement).fill).toEqual({ kind: "solid", color: { kind: "rgb", value: "123456" } });
  expect(unknown.diagnostics.map((d) => d.code)).toContain("unsupported-fill");
});

it("焦点は±1000%を超える図形の外も保持し、焦点の省略は左上の角にする", async () => {
  const stops = '<a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst>';
  const outside = await slideWith(
    `<a:gradFill>${stops}<a:path path="rect"><a:fillToRect l="-2000000" t="-80000" r="120000" b="180000"/></a:path></a:gradFill>`,
  );
  expect((outside.deck.slides[0]!.elements[0] as ShapeElement).fill).toMatchObject({
    path: { kind: "rect", focus: { left: -2000000, top: -80000, right: 120000, bottom: 180000 } },
  });
  expect(outside.diagnostics).toEqual([]);
  expect(String(new Map((await exportPptxParts(outside.deck)).data).get("ppt/slides/slide1.xml"))).toContain(
    'l="-2000000" t="-80000" r="120000" b="180000"',
  );
  const omitted = await slideWith(`<a:gradFill>${stops}<a:path path="circle"/></a:gradFill>`);
  expect((omitted.deck.slides[0]!.elements[0] as ShapeElement).fill).toMatchObject({
    path: { kind: "circle", focus: { left: 0, top: 0, right: 0, bottom: 0 } },
  });
});
