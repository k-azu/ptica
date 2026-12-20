// A diagnostic names the part and element that caused it, so a host can point a document author at the right element. Each
// case reports after other elements were converted, where a location left over from the last element would show.
import { createEmptyDeck, createSlide, type SlideElement } from "@ptica/extension-office/model";
import { PptxImportError } from "@ptica/ooxml";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";
import { NS } from "./xml.ts";

const SLIDE = "ppt/slides/slide1.xml";
const MASTER = "ppt/slideMasters/slideMaster1.xml";
const LAYOUT = "ppt/slideLayouts/slideLayout1.xml";

async function fixture(shapes: string, change: (parts: Map<string, string | Uint8Array>) => void = () => {}) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const parts = (await exportPptxParts(deck)).data;
  parts.set(SLIDE, `<p:sld xmlns:p="${NS.presentation}" xmlns:a="${NS.drawing}"><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`);
  change(parts);
  return zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}
const xfrm = (x: number) => `<a:xfrm><a:off x="${x}" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>`;
const rect = (id: number, x = 0) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
const brokenConnector = (id: number) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Connector ${id}"/><p:cNvCxnSpPr><a:stCxn id="999" idx="3"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="1000000" y="500000"/><a:ext cx="1000000" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`;

const named = (elements: SlideElement[], name: string) => elements.find((el) => el.name === name)!;

it("names the connector whose target is missing, not the element converted after it", async () => {
  const { deck, diagnostics } = importPptx(await fixture(rect(2) + brokenConnector(3) + rect(4, 3000000)));
  expect(diagnostics).toEqual([
    expect.objectContaining({
      code: "unsupported-connection",
      path: ["slides", 0, "elements", 1],
      source: { part: SLIDE, slideNumber: 1, elementId: named(deck.slides[0]!.elements, "Connector 3").id },
    }),
  ]);
});

it("names a grouped connector after the later children of its group", async () => {
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="1000000"/></a:xfrm></p:grpSpPr>${rect(6)}${brokenConnector(7)}${rect(8, 3000000)}</p:grpSp>`;
  const { deck, diagnostics } = importPptx(await fixture(group + rect(9)));
  const children = deck.slides[0]!.elements[0]!.type === "group" ? deck.slides[0]!.elements[0]!.children : [];
  expect(diagnostics).toEqual([
    expect.objectContaining({
      code: "unsupported-connection",
      path: ["slides", 0, "elements", 0, "children", 1],
      source: { part: SLIDE, slideNumber: 1, elementId: named(children, "Connector 7").id },
    }),
  ]);
});

it("reports an inherited background on each part that resolves it, without an element", async () => {
  const bytes = await fixture(rect(2), (parts) => {
    const master = parts.get(MASTER) as string;
    parts.set(
      MASTER,
      master.replace(
        /<p:bg>.*?<\/p:bg>/,
        '<p:bg><p:bgPr><a:pattFill prst="unknown"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr></a:pattFill><a:effectLst/></p:bgPr></p:bg>',
      ),
    );
  });
  const { diagnostics } = importPptx(bytes);
  expect(diagnostics.map(({ code, path, source, count }) => ({ code, path, source, count }))).toEqual([
    { code: "unsupported-fill", path: ["slides", 0], source: { part: SLIDE, slideNumber: 1 }, count: 1 },
    { code: "unsupported-fill", path: ["masters", 0], source: { part: MASTER }, count: 1 },
    { code: "unsupported-fill", path: ["masterLayouts", 0], source: { part: LAYOUT }, count: 1 },
  ]);
});

it("names the slide of a slide part that falls back from an XML extension", async () => {
  const mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
  const content = `<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice xmlns:x="urn:example:unknown" Requires="x">${rect(2)}</mc:Choice><mc:Fallback>${rect(3)}</mc:Fallback></mc:AlternateContent>`;
  const { diagnostics } = importPptx(await fixture(content + rect(4, 3000000)));
  expect(diagnostics).toEqual([
    expect.objectContaining({ code: "unsupported-alternate-content", source: { part: SLIDE, slideNumber: 1 } }),
  ]);
});

it("keeps diagnostics with the same code but different messages apart", async () => {
  const effects = (id: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(0)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:innerShdw blurRad="0" dist="0" dir="0"><a:srgbClr val="000000"/></a:innerShdw></a:effectLst><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d></p:spPr></p:sp>`;
  const { diagnostics } = importPptx(await fixture(effects(2) + effects(3)));
  expect(diagnostics.map(({ code, message, count }) => ({ code, message, count }))).toEqual([
    { code: "unsupported-effects", message: "Omitted effects such as inner shadows and transformed shadows.", count: 2 },
    { code: "unsupported-effects", message: "Omitted 3-D effects.", count: 2 },
  ]);
});

it.each([
  ["a frame", '<a:off x="0.5" y="0"/>', ""],
  ["a color", '<a:off x="0" y="0"/>', '<a:solidFill><a:srgbClr val="FF0000"><a:lumMod val="half"/></a:srgbClr></a:solidFill>'],
])("names the master part for an invalid value in %s of a master element", async (_, offset, fill) => {
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="90" name="Broken"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${offset}<a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr></p:sp>`;
  const bytes = await fixture(rect(2), (parts) => {
    const master = parts.get(MASTER) as string;
    parts.set(MASTER, master.replace("</p:spTree>", `${shape}</p:spTree>`));
  });
  expect(() => importPptx(bytes)).toThrow(PptxImportError);
  expect(() => importPptx(bytes)).toThrow(expect.objectContaining({ code: "invalid-value", part: MASTER }));
});

it("names the master or layout part of a document check's warning about one of its elements", async () => {
  const line = (id: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Line ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>label</a:t></a:r></a:p></p:txBody></p:sp>`;
  const bytes = await fixture(line(40), (parts) => {
    for (const [part, id] of [
      [MASTER, 90],
      [LAYOUT, 91],
    ] as const)
      parts.set(part, (parts.get(part) as string).replace("</p:spTree>", `${line(id)}</p:spTree>`));
  });
  const warnings = importPptx(bytes).diagnostics.filter((d) => d.code === "line-with-text");
  expect(warnings.map(({ path, source }) => ({ surface: path[0], source }))).toEqual([
    { surface: "slides", source: { part: SLIDE, slideNumber: 1 } },
    { surface: "masters", source: { part: MASTER } },
    { surface: "masterLayouts", source: { part: LAYOUT } },
  ]);
});
