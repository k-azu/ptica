import { MAX_LENGTH_EMU } from "@ptica/drawingml";
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  type ShapeElement,
  type SlideElement,
  validateDeck,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { readChart } from "./chart.ts";
import { ImportDiagnostics } from "./diagnostics.ts";
import { importLimits } from "./limits.ts";
import { readXml } from "./xml.ts";

function zipMap(parts: Map<string, string | Uint8Array>): Uint8Array {
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}

const loneSurrogate = (text: string) => /[\uD800-\uDFFF]/.test(text.replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, ""));

async function baseParts(): Promise<Map<string, string | Uint8Array>> {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("box", "rect", createFrame(0, 0, 2000000, 1000000))]));
  return (await exportPptxParts(deck)).data;
}

describe("PPTX importer hardening and graceful degradation", () => {
  it("applies group scaling and translation before limiting child coordinates", async () => {
    const parts = await baseParts();
    const path = "ppt/slides/slide1.xml";
    const xml = parts.get(path) as string;
    parts.set(
      path,
      xml.replace(
        /<p:sp>.*?<\/p:sp>/s,
        (shape) =>
          '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="90" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
          '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/>' +
          '<a:chOff x="300000000" y="0"/><a:chExt cx="100000000" cy="1000000"/></a:xfrm></p:grpSpPr>' +
          shape.replace('x="0"', 'x="300000000"').replace('cx="2000000"', 'cx="100000000"') +
          "</p:grpSp>",
      ),
    );
    const result = importPptx(zipMap(parts));
    expect(result.deck.slides[0]!.elements[0]).toMatchObject({
      type: "group",
      children: [{ frame: createFrame(0, 0, 2000000, 1000000) }],
    });
    expect(result.diagnostics.some((d) => d.code === "invalid-frame")).toBe(false);
  });

  it("clamps negative frame extents, negative shadow values, line width, gradient stop positions, and invalid tile attributes", async () => {
    const parts = await baseParts();
    let slide = String(parts.get("ppt/slides/slide1.xml"));
    slide = slide.replace(/cx="2000000" cy="1000000"/, 'cx="-500" cy="-100"');
    slide = slide.replace(
      /(<p:spPr>[\s\S]*?)<a:solidFill>[\s\S]*?<\/a:solidFill>/,
      '$1<a:gradFill><a:gsLst><a:gs pos="-5000"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="150000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="-9000000" scaled="0"/></a:gradFill><a:ln w="-100"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="-50" dist="-20" dir="0"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>',
    );
    parts.set("ppt/slides/slide1.xml", slide);

    const imported = importPptx(zipMap(parts));
    const shape = imported.deck.slides[0]!.elements[0] as ShapeElement;
    expect(shape.frame.cx).toBe(0);
    expect(shape.frame.cy).toBe(0);
    expect(shape.fill.kind).toBe("gradient");
    if (shape.fill.kind === "gradient") {
      expect(shape.fill.stops.map((s) => s.position)).toEqual([0, 100000]);
      expect(shape.fill.angle).toBe(12600000);
    }
    expect(shape.line.kind === "solid" && shape.line.width).toBe(0);
    expect(shape.shadow?.blurRadius).toBe(0);
    expect(shape.shadow?.distance).toBe(0);
    expect(imported.diagnostics.map(({ code, action, count }) => ({ code, action, count }))).toEqual([
      { code: "invalid-frame", action: "approximated", count: 1 },
      { code: "approximated-gradient", action: "approximated", count: 2 },
      { code: "unsupported-line", action: "approximated", count: 1 },
      { code: "invalid-effect", action: "approximated", count: 1 },
    ]);
  });

  it("clamps out-of-range text attributes and rejects unknown blipFill tile alignment/flip", async () => {
    const png = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f,
      0x15, 0xc4, 0x89,
    ]);
    const deck = createEmptyDeck();
    deck.assets.push({ id: "img", kind: "image", uri: "asset:img", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
    deck.slides.push(
      createSlide("s", [
        createShape("box", "rect", createFrame(0, 0, 2000000, 1000000), {
          fill: {
            kind: "image",
            assetId: "img",
            crop: { left: 0, top: 0, right: 0, bottom: 0 },
            tile: { x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment: "tl", flip: "none" },
          },
          text: {
            insets: { left: 0, top: 0, right: 0, bottom: 0 },
            anchor: "top",
            wrap: true,
            autofit: { kind: "none" },
            paragraphs: [
              {
                align: "left",
                level: 0,
                marginLeft: 0,
                indent: 0,
                lineSpacing: { kind: "percent", value: 100000 },
                spaceBefore: { kind: "points", value: 0 },
                spaceAfter: { kind: "points", value: 0 },
                bullet: { kind: "none" },
                inlines: [
                  {
                    type: "text",
                    text: "Hello",
                    style: {
                      lang: "en-US",
                      size: 1800,
                      bold: false,
                      italic: false,
                      underline: "none",
                      strike: false,
                      baseline: 0,
                      characterSpacing: 0,
                      color: { kind: "rgb", value: "000000" },
                      fonts: { latin: { kind: "theme", value: "minor" }, eastAsian: { kind: "theme", value: "minor" } },
                    },
                  },
                ],
                endStyle: {
                  lang: "en-US",
                  size: 1800,
                  bold: false,
                  italic: false,
                  underline: "none",
                  strike: false,
                  baseline: 0,
                  characterSpacing: 0,
                  color: { kind: "rgb", value: "000000" },
                  fonts: { latin: { kind: "theme", value: "minor" }, eastAsian: { kind: "theme", value: "minor" } },
                },
              },
            ],
          },
        }),
      ]),
    );
    const parts = (await exportPptxParts(deck, { resolveAsset: () => png })).data;
    let slide = String(parts.get("ppt/slides/slide1.xml"));
    slide = slide.replace(/algn="tl"/, 'algn="invalid"').replace(/flip="none"/, 'flip="bogus"');
    slide = slide
      .replace(/sz="1800"/, 'sz="-50"')
      .replace(/<a:pPr/, '<a:pPr lvl="99"')
      .replace(/marL="0"/, 'marL="-20"');
    parts.set("ppt/slides/slide1.xml", slide);

    const imported = importPptx(zipMap(parts));
    const shape = imported.deck.slides[0]!.elements[0] as ShapeElement;
    expect(shape.fill.kind === "image" && shape.fill.tile?.alignment).toBe("tl");
    expect(shape.fill.kind === "image" && shape.fill.tile?.flip).toBe("none");
    expect(shape.text!.paragraphs[0]!.level).toBe(8);
    expect(shape.text!.paragraphs[0]!.marginLeft).toBe(0);
    expect(shape.text!.paragraphs[0]!.inlines[0]!.style.size).toBe(100);
  });

  it("degrades malformed custom geometry gracefully to a rectangle instead of failing import", async () => {
    const parts = await baseParts();
    const badCustom =
      '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst><a:ahXY/></a:ahLst><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="100" h="100" unknownAttr="1"><a:moveTo><a:pt x="0"/></a:moveTo></a:path></a:pathLst></a:custGeom>';
    parts.set(
      "ppt/slides/slide1.xml",
      String(parts.get("ppt/slides/slide1.xml")).replace(/<a:prstGeom[^>]*>[\s\S]*?<\/a:prstGeom>/, badCustom),
    );
    const imported = importPptx(zipMap(parts));
    const shape = imported.deck.slides[0]!.elements[0] as ShapeElement;
    expect(shape.geometry).toBe("rect");
    expect(shape.customGeometry).toBeUndefined();
    expect(imported.diagnostics.some((d) => d.code === "unsupported-geometry")).toBe(true);
  });

  it("shortens a long element name and description by code points without splitting surrogate pairs", async () => {
    // OOXML sets no length on cNvPr name and descr, and alternative text can be long.
    const parts = await baseParts();
    const longEmoji = "😀".repeat(300);
    const description = `a${"😀".repeat(5000)}`;
    parts.set(
      "ppt/slides/slide1.xml",
      String(parts.get("ppt/slides/slide1.xml")).replace(/name="Shape box"/, `name="${longEmoji}" descr="${description}"`),
    );
    const imported = importPptx(zipMap(parts));
    const element = imported.deck.slides[0]!.elements[0]!;
    expect([...element.name]).toHaveLength(256);
    expect([...element.description]).toHaveLength(4096);
    expect(loneSurrogate(element.name) || loneSurrogate(element.description)).toBe(false);
  });

  it("truncates chart labels and separators by code points without splitting surrogate pairs", () => {
    // The leading letter puts each pair across the 256th UTF-16 unit.
    const emojiLabel = `a${"🎉".repeat(300)}`;
    const chartXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx><c:v>${emojiLabel}</c:v></c:tx>
          <c:dLbls><c:showVal val="1"/><c:separator>${emojiLabel}</c:separator></c:dLbls>
          <c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${emojiLabel}</c:v></c:pt></c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>10</c:v></c:pt></c:numLit></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;
    const ctx = { limits: importLimits(), diagnostics: new ImportDiagnostics(100), nodes: 0 };
    const root = readXml(strToU8(chartXml), "ppt/charts/chart1.xml", ctx);
    const parsed = readChart(root, { color: () => ({ kind: "rgb", value: "000000" }) }, () => {});
    expect(parsed).toBeDefined();
    expect([...parsed!.categories[0]!]).toHaveLength(256);
    expect([...parsed!.series[0]!.name]).toHaveLength(256);
    expect([...parsed!.series[0]!.dataLabels!.separator!]).toHaveLength(256);
    expect(loneSurrogate(parsed!.categories[0]!) || loneSurrogate(parsed!.series[0]!.name)).toBe(false);
  });

  it("imports a slide whose values are all out of range", async () => {
    const parts = await baseParts();
    const slide = String(parts.get("ppt/slides/slide1.xml")).replace(
      /<p:sp>.*?<\/p:sp>/s,
      '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Extreme"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
        '<a:xfrm rot="999999999999"><a:off x="-999999999999" y="0"/><a:ext cx="-500" cy="9999999999999"/></a:xfrm>' +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
        '<a:ln w="-100"><a:solidFill><a:srgbClr val="ZZZZZZ"/></a:solidFill></a:ln></p:spPr>' +
        '<p:txBody><a:bodyPr lIns="-10" rIns="0" tIns="999999999" bIns="-5"/><a:lstStyle/>' +
        '<a:p><a:r><a:rPr sz="99999999" b="notabool"/><a:t>Safe text</a:t></a:r></a:p></p:txBody></p:sp>',
    );
    parts.set("ppt/slides/slide1.xml", slide);
    const imported = importPptx(zipMap(parts));
    expect(validateDeck(imported.deck).filter((d) => d.severity === "error")).toEqual([]);
    expect(imported.deck.slides[0]!.elements[0]).toMatchObject({ name: "Extreme", frame: { cx: 0, cy: MAX_LENGTH_EMU } });
    expect(imported.diagnostics.some((d) => d.code === "invalid-frame")).toBe(true);
  });

  it("imports again what it exported for groups nested 100 levels deep", async () => {
    let element: SlideElement = createShape("leaf", "rect", createFrame(0, 0, 1000000, 1000000));
    for (let i = 0; i < 100; i++) element = createGroup(`g${i}`, [element]);
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [element]));
    const imported = importPptx((await exportPptx(deck)).data);
    let depth = 0;
    for (let el = imported.deck.slides[0]!.elements[0]; el?.type === "group"; el = el.children[0]) depth++;
    expect(depth).toBe(100);
  });
});
