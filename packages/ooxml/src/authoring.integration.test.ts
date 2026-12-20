import { type ChartElement, isChartElement } from "@ptica/extension-chart";
import { type ImageElement, type ShapeElement, validateDeck } from "@ptica/extension-office/model";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { authoringDeck, authoringImages, CHART_OPTIONS } from "../examples/authoring-deck.ts";

// Exports the authoring sample twice to compare the bytes.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

const resolveAsset = (asset: { id: string }) => authoringImages[asset.id]!;
const roundTrip = async () => {
  const deck = authoringDeck();
  const data = (await exportPptx(deck, { resolveAsset })).data;
  return { deck, data, imported: importPptx(data) };
};
const xml = (data: Uint8Array, path: string) => strFromU8(unzipSync(data)[path]!);
const secondRoundTrip = async () => {
  const { imported } = await roundTrip();
  const again = await exportPptx(imported.deck, { resolveAsset: (asset) => imported.images[asset.id]! });
  return { imported, reimported: importPptx(again.data) };
};

describe("資料作成の機能の入出力", () => {
  it("同じ入力から同じバイト列を出す", { timeout: HEAVY_TEST_TIMEOUT }, async () => {
    const deck = authoringDeck();
    expect(validateDeck(deck).filter((d) => d.severity === "error")).toEqual([]);
    expect((await exportPptx(deck, { resolveAsset })).data).toEqual((await exportPptx(deck, { resolveAsset })).data);
  });

  it.each(CHART_OPTIONS.map(([name], i) => [name, i] as const))("グラフの指定が往復する: %s", async (_, i) => {
    const { deck, imported } = await roundTrip();
    const chart = (d: typeof deck) => (d.slides[i]!.elements.find((el) => isChartElement(el)) as ChartElement).data;
    expect(chart(imported.deck)).toEqual(chart(deck));
  });

  it("データラベルは種類ごとのXSDの順序で書き、積み上げの棒に外側を書かない", async () => {
    const { data } = await roundTrip();
    const bar = xml(data, "ppt/charts/chart1.xml");
    expect(bar).toMatch(/<\/c:ser><c:dLbls>.*<c:dLblPos val="outEnd"\/>.*<\/c:dLbls><c:gapWidth/);
    expect(bar).toContain('<c:max val="3000"/><c:min val="0"/>');
    expect(bar).toContain('<c:majorUnit val="1000"/>');
    expect(xml(data, "ppt/charts/chart2.xml")).toContain('<c:dLblPos val="ctr"/>');
    expect(xml(data, "ppt/charts/chart3.xml")).not.toContain("<c:legend>");
    expect(xml(data, "ppt/charts/chart5.xml")).not.toContain("<c:dLblPos");
  });

  it("非表示スライドを show=0 で往復する", async () => {
    const { deck, data, imported } = await roundTrip();
    const index = deck.slides.findIndex((s) => s.id === "hidden");
    expect(xml(data, `ppt/slides/slide${index + 1}.xml`)).toContain('show="0"');
    expect(imported.deck.slides[index]!.hidden).toBe(true);
    expect(imported.deck.slides[0]!.hidden).toBeUndefined();
    expect(imported.diagnostics.map((d) => d.code)).not.toContain("hidden-slide");
  });

  it("フッターと日付を入力枠とフィールドで往復し、原本にも枠を置く", async () => {
    const { data, imported } = await roundTrip();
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
    expect(imported.diagnostics.map((d) => d.code)).not.toContain("unsupported-field");
  });

  it("画像の塗り・切り抜き・SVGを往復する", async () => {
    const { deck, data, imported } = await roundTrip();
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

  it("exports the imported document again and imports the same document", async () => {
    const { imported, reimported } = await secondRoundTrip();
    expect(reimported.deck).toEqual(imported.deck);
    expect(reimported.images).toEqual(imported.images);
    expect(reimported.diagnostics).toEqual(imported.diagnostics);
  });
});
