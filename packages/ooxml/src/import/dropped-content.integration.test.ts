// Content that the model cannot keep is reported, so a document author can see what an imported deck lost. Each case is a
// synthetic slide written over an exported empty deck.
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { NS } from "./xml.ts";

const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function fixture(shapes: string, theme?: (xml: string) => string) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const parts = (await exportPptxParts(deck)).data;
  parts.set(
    "ppt/slides/slide1.xml",
    `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}" xmlns:r="${R}" xmlns:p14="${P14}"><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`,
  );
  if (theme) for (const [name, xml] of parts) if (name.startsWith("ppt/theme/") && typeof xml === "string") parts.set(name, theme(xml));
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
const shape = (id: number, { ln = "", style = "", rPr = "", lstStyle = "", text = "Text", cNvPr = "", prst = "rect" } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}">${cNvPr}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>${ln}</p:spPr>${style}<p:txBody><a:bodyPr/><a:lstStyle>${lstStyle}</a:lstStyle><a:p><a:r><a:rPr lang="en-US">${rPr}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
const run = (attributes: string, children = "") =>
  shape(2, { rPr: children }).replace('<a:rPr lang="en-US">', `<a:rPr lang="en-US" ${attributes}>`);
const codes = (bytes: Uint8Array) => importPptx(bytes).diagnostics.map((d) => d.code);

describe("character properties", () => {
  it.each([
    ["unsupported-strike", run('strike="dblStrike"')],
    ["unsupported-text-fill", run("", '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs></a:gsLst></a:gradFill>')],
    ["unsupported-text-fill", run("", "<a:noFill/>")],
    ["unsupported-text-outline", run("", '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>')],
    ["unsupported-text-effect", run("", '<a:effectLst><a:outerShdw blurRad="38100"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>')],
    ["unsupported-highlight", run("", '<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>')],
    ["unsupported-symbol-font", run("", '<a:sym typeface="Wingdings"/>')],
  ])("reports %s with the element", async (code, xml) => {
    const { deck, diagnostics } = importPptx(await fixture(xml));
    const elementId = deck.slides[0]!.elements[0]!.id;
    expect(diagnostics).toEqual([
      expect.objectContaining({ code, action: "approximated", source: { part: "ppt/slides/slide1.xml", slideNumber: 1, elementId } }),
    ]);
  });

  it("stays quiet for what the model keeps, and resolves inherited properties first", async () => {
    expect(codes(await fixture(run('strike="sngStrike"', '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:effectLst/>')))).toEqual(
      [],
    );
    expect(codes(await fixture(run("", "<a:ln><a:noFill/></a:ln>")))).toEqual([]);
    // The list style's shadow is removed by the run, and a highlight on a run with no text shows nothing.
    const shadow =
      '<a:lvl1pPr><a:defRPr><a:effectLst><a:outerShdw><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:defRPr></a:lvl1pPr>';
    expect(codes(await fixture(shape(2, { lstStyle: shadow, rPr: "<a:effectLst/>" })))).toEqual([]);
    expect(codes(await fixture(shape(2, { lstStyle: shadow })))).toEqual(["unsupported-text-effect"]);
    expect(codes(await fixture(shape(2, { rPr: '<a:highlight><a:srgbClr val="FFFF00"/></a:highlight>', text: " " })))).toEqual([]);
  });
});

describe("shape outlines", () => {
  const solid = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
  const connector = (ln: string) =>
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="Connector"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>${ln}</p:spPr></p:cxnSp>`;
  it.each([
    ["unsupported-line-compound", shape(2, { ln: `<a:ln w="38100" cmpd="dbl">${solid}</a:ln>` })],
    ["unsupported-line-dash", shape(2, { ln: `<a:ln>${solid}<a:custDash><a:ds d="100000" sp="50000"/></a:custDash></a:ln>` })],
    ["unsupported-line-cap", shape(2, { prst: "arc", ln: `<a:ln cap="rnd">${solid}</a:ln>` })],
    ["unsupported-line-cap", connector(`<a:ln cap="sq">${solid}</a:ln>`)],
    ["unsupported-line-cap", shape(2, { ln: `<a:ln cap="rnd">${solid}<a:prstDash val="dash"/></a:ln>` })],
    ["unsupported-line-join", shape(2, { ln: `<a:ln w="38100">${solid}<a:bevel/></a:ln>` })],
  ])("reports %s", async (code, xml) => {
    expect(codes(await fixture(xml))).toEqual([code]);
  });

  it("leaves out a cap or join that cannot be seen", async () => {
    // A solid outline of a closed shape has no ends, and a join on a thin line differs by a fraction of a point.
    expect(codes(await fixture(shape(2, { ln: `<a:ln cap="rnd">${solid}</a:ln>` })))).toEqual([]);
    expect(codes(await fixture(shape(2, { ln: `<a:ln w="9525">${solid}<a:round/></a:ln>` })))).toEqual([]);
  });

  it("judges the outline that applies after the theme and the shape's own outline", async () => {
    expect(
      codes(
        await fixture(
          shape(2, { prst: "arc", ln: `<a:ln w="38100" cap="flat" cmpd="sng">${solid}<a:prstDash val="dash"/><a:miter/></a:ln>` }),
        ),
      ),
    ).toEqual([]);
    expect(
      codes(await fixture(shape(2, { prst: "arc", ln: `<a:ln w="38100" cmpd="tri" cap="rnd"><a:noFill/><a:round/></a:ln>` }))),
    ).toEqual([]);
    const theme = (xml: string) =>
      xml
        .replace('<a:lnStyleLst><a:ln w="12700">', '<a:lnStyleLst><a:ln w="12700" cap="rnd">')
        .replace('<a:schemeClr val="phClr"/></a:solidFill></a:ln>', '<a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln>');
    const style =
      '<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef></p:style>';
    expect(codes(await fixture(shape(2, { prst: "arc", style, ln: '<a:ln w="38100"/>' }), theme)).sort()).toEqual([
      "unsupported-line-cap",
      "unsupported-line-join",
    ]);
    expect(codes(await fixture(shape(2, { prst: "arc", style, ln: '<a:ln w="38100" cap="flat"><a:miter/></a:ln>' }), theme))).toEqual([]);
  });
});

describe("media and actions", () => {
  const picture = (nvPr: string) =>
    `<p:pic><p:nvPicPr><p:cNvPr id="3" name="Clip"/><p:cNvPicPr/><p:nvPr>${nvPr}</p:nvPr></p:nvPicPr><p:blipFill><a:blip/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;

  it("reports a video or audio clip that becomes its poster image", async () => {
    for (const nvPr of [
      '<a:videoFile r:link=""/>',
      '<a:audioFile r:link=""/>',
      '<p:extLst><p:ext uri="{DAA4B4D4-6D30-4E5A-9F57-1AF77E8ED4F2}"><p14:media r:embed=""/></p:ext></p:extLst>',
    ]) {
      const { deck, diagnostics } = importPptx(await fixture(picture(nvPr)));
      const elementId = deck.slides[0]!.elements[0]!.id;
      expect(diagnostics).toEqual(
        expect.arrayContaining([expect.objectContaining({ code: "unsupported-media", source: expect.objectContaining({ elementId }) })]),
      );
    }
  });

  it("reports a link or action on an element", async () => {
    const action = '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>';
    const { deck, diagnostics } = importPptx(await fixture(shape(2, { cNvPr: action })));
    const elementId = deck.slides[0]!.elements[0]!.id;
    expect(diagnostics).toEqual([
      expect.objectContaining({ code: "unsupported-action", action: "omitted", source: expect.objectContaining({ elementId }) }),
    ]);
    expect(codes(await fixture(shape(2, { cNvPr: '<a:hlinkHover r:id=""/>' })))).toEqual(["unsupported-action"]);
  });
});
