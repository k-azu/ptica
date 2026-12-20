// Import writes Japanese text into the document for content it cannot convert and for missing names. Hosts can replace it.
import { type ChartElement, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, type Deck, type SlideElement } from "@ptica/extension-office/model";
import { type ImportLabels, PptxImportError } from "@ptica/ooxml";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptxParts, importPptx } from "../../../../tests/fixtures/office-sdk.ts";

const frame = '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>';
/** A deck whose import needs every label that can be tested without SmartArt or table fixtures. */
async function source(): Promise<Uint8Array> {
  const deck = createEmptyDeck();
  const chart = createChart("chart", createFrame(0, 0, 4000000, 3000000), {
    kind: "bar",
    title: "Title",
    categories: ["A", "B"],
    series: [{ name: "Named", values: [1, 2], color: { kind: "theme", value: "accent1" } }],
  } as ChartElement["data"]);
  deck.slides.push(createSlide("s", [chart]));
  deck.sections = [{ id: "section", name: "Section", slideIds: ["s"] }];
  const parts = Object.fromEntries((await exportPptxParts(deck)).data) as Record<string, string | Uint8Array>;
  const edit = (path: string, change: (xml: string) => string) => {
    parts[path] = change(parts[path] as string);
  };
  // Names that the source leaves out.
  edit("ppt/theme/theme1.xml", (xml) => xml.replace(' name="Ptica"', ""));
  edit("ppt/slideLayouts/slideLayout1.xml", (xml) => xml.replace(/<p:cSld name="[^"]*">/, "<p:cSld>"));
  edit("ppt/charts/chart1.xml", (xml) => xml.replace(/(<c:ser>.*?)<c:tx>.*?<\/c:tx>/, "$1"));
  edit("ppt/presentation.xml", (xml) => xml.replace('<p14:section name="Section"', '<p14:section name=""'));
  // Content that import cannot convert: an image without data, a group without child extents and an unknown element.
  edit("ppt/slides/slide1.xml", (xml) =>
    xml.replace(
      "</p:spTree>",
      `<p:pic><p:nvPicPr><p:cNvPr id="90" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdMissing"/></p:blipFill>${frame.replace("</p:spPr>", '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>')}</p:pic>` +
        `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="91" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:grpSp>` +
        `<p:contentPart><p:nvContentPartPr><p:cNvPr id="92" name="Ink"/><p:cNvContentPartPr/><p:nvPr/></p:nvContentPartPr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm></p:contentPart>` +
        "</p:spTree>",
    ),
  );
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
}

/** The text that import wrote, by where it went. */
function written(deck: Deck) {
  const text = (el: SlideElement | undefined) =>
    el?.type === "shape"
      ? el.text?.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join("")).join("")
      : undefined;
  const elements = deck.slides[0]!.elements;
  const chart = elements.find((el) => el.id === "chart" || el.type === "custom") as ChartElement | undefined;
  return {
    frames: Object.fromEntries(elements.filter((el) => el.type === "shape").map((el) => [el.name, text(el)])),
    series: chart?.data.series.map((series) => series.name),
    theme: deck.theme.name,
    master: deck.masters?.[0]?.name,
    layout: deck.masterLayouts?.[0]?.name,
    section: deck.sections?.[0]?.name,
  };
}

it("keeps the Japanese text by default", async () => {
  expect(written(importPptx(await source()).deck)).toEqual({
    frames: { Group: "未対応のグループ", Ink: "未対応の要素", Picture: "画像を読み込めません" },
    series: ["系列1"],
    theme: "インポート",
    master: "マスター",
    layout: "レイアウト",
    section: "セクション",
  });
});

it("writes the host's labels into the document", async () => {
  const labels: Partial<ImportLabels> = {
    unsupportedGroup: "Unsupported group",
    unsupportedElement: "Unsupported element",
    unreadableImage: "Image unavailable",
    seriesName: (index) => `Series ${index + 1}`,
    themeName: "Imported",
    masterName: "Master",
    layoutName: "Layout",
    sectionName: "Section",
  };
  const { deck } = importPptx(await source(), { labels });
  expect(written(deck)).toEqual({
    frames: { Group: "Unsupported group", Ink: "Unsupported element", Picture: "Image unavailable" },
    series: ["Series 1"],
    theme: "Imported",
    master: "Master",
    layout: "Layout",
    section: "Section",
  });
});

it.each<[string, Partial<ImportLabels>, string]>([
  ["an empty name", { masterName: "" }, "masterName"],
  ["a name longer than 120 characters", { layoutName: "x".repeat(121) }, "layoutName"],
  ["an empty series name", { seriesName: () => "" }, "seriesName"],
  ["a frame text with a line break", { unsupportedElement: "Two\nlines" }, "unsupportedElement"],
  ["a control character", { unreadableImage: "Image\u0001" }, "unreadableImage"],
  ["a lone surrogate", { themeName: "Theme\uD800" }, "themeName"],
  ["a section name longer than 120 characters", { sectionName: "x".repeat(121) }, "sectionName"],
])("refuses %s with the label's key, before the document would be invalid", async (_, labels, key) => {
  let error: unknown;
  try {
    importPptx(await source(), { labels });
  } catch (e) {
    error = e;
  }
  expect(error).toBeInstanceOf(PptxImportError);
  expect((error as PptxImportError).code).toBe("invalid-options");
  expect((error as Error).message).toContain(key);
});

it("counts a label's length by code point, as the schema does", async () => {
  const label = "😀".repeat(120);
  expect(written(importPptx(await source(), { labels: { unsupportedElement: label, masterName: label } }).deck)).toMatchObject({
    frames: { Ink: label },
    master: label,
  });
});
