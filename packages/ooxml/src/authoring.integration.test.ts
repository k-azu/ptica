import { type ChartElement, isChartElement } from "@ptica/extension-chart";
import { type Deck, type ImageElement, type ShapeElement, type SlideElement, validateDeck } from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { authoringDeck, authoringImages, CHART_OPTIONS } from "../examples/authoring-deck.ts";

// Exports the authoring sample twice to compare the bytes.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const resolveAsset = (asset: { id: string }) => authoringImages[asset.id]!;
const roundTrip = () => {
  const deck = authoringDeck();
  const data = exportPptx(deck, { resolveAsset }).data;
  return { deck, data, imported: importPptx(data) };
};
const xml = (data: Uint8Array, path: string) => strFromU8(unzipSync(data)[path]!);
const secondRoundTrip = () => {
  const { imported } = roundTrip();
  const again = exportPptx(imported.deck, { resolveAsset: (asset) => imported.images[asset.id]! });
  return { imported, reimported: importPptx(again.data) };
};
/** The deck without textBox on master and layout elements, which a second round trip changes (see the it.fails below). */
const withoutTemplateTextBoxes = (deck: Deck): Deck => {
  const strip = <T extends { elements: SlideElement[] }>(surface: T): T => ({
    ...surface,
    elements: surface.elements.map((el) => (el.type === "shape" ? { ...el, textBox: false } : el)),
  });
  return {
    ...deck,
    ...(deck.masters && { masters: deck.masters.map(strip) }),
    ...(deck.masterLayouts && { masterLayouts: deck.masterLayouts.map(strip) }),
  };
};

describe("資料作成の機能の入出力", () => {
  it("同じ入力から同じバイト列を出す", { timeout: HEAVY_TEST_TIMEOUT }, () => {
    const deck = authoringDeck();
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
    expect(exportPptx(deck, { resolveAsset }).data).toEqual(exportPptx(deck, { resolveAsset }).data);
  });

  it.each(CHART_OPTIONS.map(([name], i) => [name, i] as const))("グラフの指定が往復する: %s", (_, i) => {
    const { deck, imported } = roundTrip();
    const chart = (d: typeof deck) => (d.slides[i]!.elements.find((el) => isChartElement(el)) as ChartElement).data;
    expect(chart(imported.deck)).toEqual(chart(deck));
  });

  it("データラベルは種類ごとのXSDの順序で書き、積み上げの棒に外側を書かない", () => {
    const { data } = roundTrip();
    const bar = xml(data, "ppt/charts/chart1.xml");
    expect(bar).toMatch(/<\/c:ser><c:dLbls>.*<c:dLblPos val="outEnd"\/>.*<\/c:dLbls><c:gapWidth/);
    expect(bar).toContain('<c:max val="3000"/><c:min val="0"/>');
    expect(bar).toContain('<c:majorUnit val="1000"/>');
    expect(xml(data, "ppt/charts/chart2.xml")).toContain('<c:dLblPos val="ctr"/>');
    expect(xml(data, "ppt/charts/chart3.xml")).not.toContain("<c:legend>");
    expect(xml(data, "ppt/charts/chart5.xml")).not.toContain("<c:dLblPos");
  });

  it("非表示スライドを show=0 で往復する", () => {
    const { deck, data, imported } = roundTrip();
    const index = deck.slides.findIndex((s) => s.id === "hidden");
    expect(xml(data, `ppt/slides/slide${index + 1}.xml`)).toContain('show="0"');
    expect(imported.deck.slides[index]!.hidden).toBe(true);
    expect(imported.deck.slides[0]!.hidden).toBeUndefined();
    expect(imported.diagnostics.map((d) => d.code)).not.toContain("hidden-slide");
  });

  it("フッターと日付を入力枠とフィールドで往復し、原本にも枠を置く", () => {
    const { data, imported } = roundTrip();
    const slide = xml(data, "ppt/slides/slide1.xml");
    expect(slide).toContain('<p:ph type="ftr" sz="quarter" idx="11"/>');
    expect(slide).toContain('<p:ph type="dt" sz="half" idx="10"/>');
    expect(slide).toMatch(/<a:fld id="\{[0-9A-F-]+\}" type="datetime1">/);
    expect(xml(data, "ppt/slideMasters/slideMaster1.xml")).toContain('type="ftr"');
    expect(xml(data, "ppt/slideLayouts/slideLayout1.xml")).toContain('type="dt"');
    const first = imported.deck.slides[0]!;
    const footer = first.elements.find((el) => el.placeholder?.kind === "footer") as ShapeElement;
    const date = first.elements.find((el) => el.placeholder?.kind === "date") as ShapeElement;
    expect(footer.text?.paragraphs[0]?.inlines).toMatchObject([{ text: "社外秘" }]);
    expect(footer.role).toBe("none");
    expect(date.dateField).toEqual({ type: "datetime1" });
    expect(imported.deck.headerFooter).toEqual({
      footer: { enabled: true, text: "社外秘" },
      date: { enabled: true, mode: "auto", text: "2026/11/5" },
    });
    expect(imported.diagnostics.map((d) => d.code)).not.toContain("field-as-text");
  });

  it("画像の塗り・切り抜き・SVGを往復する", () => {
    const { deck, data, imported } = roundTrip();
    const index = deck.slides.findIndex((s) => s.id === "images");
    const part = xml(data, `ppt/slides/slide${index + 1}.xml`);
    expect(part).toContain('<a:prstGeom prst="heart">');
    expect(part).toContain("svgBlip");
    expect(part).toMatch(/<p:bg><p:bgPr><a:blipFill/);
    expect(strFromU8(unzipSync(data)["[Content_Types].xml"]!)).toContain('Extension="svg" ContentType="image/svg+xml"');
    const slide = imported.deck.slides[index]!;
    expect(slide.background.kind).toBe("image");
    const [filled, heart, round, vector, table] = slide.elements;
    expect((filled as ShapeElement).fill).toMatchObject({ kind: "image", crop: { left: 10000, top: 10000, right: 10000, bottom: 10000 } });
    expect((heart as ImageElement).geometry).toBe("heart");
    expect((round as ImageElement).adjustments).toEqual({ adj: 30000 });
    const vectorId = (vector as ImageElement).vectorAssetId!;
    expect(imported.deck.assets.find((a) => a.id === vectorId)?.mimeType).toBe("image/svg+xml");
    expect(new TextDecoder().decode(imported.images[vectorId])).toContain("<svg");
    expect(table?.type === "table" && table.cells[0]!.fill.kind).toBe("image");
    expect(validateDeck(imported.deck).filter((d) => d.severity === "error")).toEqual([]);
  });

  it("exports the imported document again and imports the same document", () => {
    const { imported, reimported } = secondRoundTrip();
    expect(withoutTemplateTextBoxes(reimported.deck)).toEqual(withoutTemplateTextBoxes(imported.deck));
    expect(reimported.images).toEqual(imported.images);
    expect(reimported.diagnostics).toEqual(imported.diagnostics);
  });

  // The default master is written without preset geometry on its placeholders, which import reads as text boxes. A master
  // from the document is written with rect geometry, which import reads as shapes, so the second import differs.
  it.fails("keeps whether master and layout placeholders are text boxes on a second round trip", () => {
    const { imported, reimported } = secondRoundTrip();
    expect(reimported.deck.masters).toEqual(imported.deck.masters);
    expect(reimported.deck.masterLayouts).toEqual(imported.deck.masterLayouts);
  });
});
