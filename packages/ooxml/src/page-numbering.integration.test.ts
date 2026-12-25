import { isElementVisible } from "@ptica/core/engine";
import { createEmptyDeck, createSlide, Editor, pageNumberElement, setPageNumbering } from "@ptica/extension-office/model";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx } from "../../../tests/fixtures/office-sdk.ts";
import { importPptx } from "./basic.ts";

function numbered() {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("cover"), createSlide("body"), createSlide("end")];
  const e = new Editor(deck);
  expect(e.transact({ operations: setPageNumbering(e.deck, { enabled: true, start: 0, hideFirst: true }) }).ok).toBe(true);
  return e;
}

it("ネイティブの番号・開始値・非表示を決定的に出力し、再読込後も並べ替えで更新する", async () => {
  const e = numbered();
  const result = await exportPptx(e.deck);
  expect((await exportPptx(e.deck)).data).toEqual(result.data);
  const parts = unzipSync(result.data);
  expect(strFromU8(parts["ppt/presentation.xml"]!)).toContain('firstSlideNum="0"');
  const ids = [];
  for (let i = 1; i <= 3; i++) {
    const xml = strFromU8(parts[`ppt/slides/slide${i}.xml`]!);
    expect(xml).toContain('type="slidenum"');
    expect(xml.includes('hidden="1"')).toBe(i === 1);
    ids.push(xml.match(/<a:fld id="([^"]+)"/)![1]);
  }
  expect(new Set(ids).size).toBe(3);
  const imported = importPptx(result.data);
  expect(imported.diagnostics.filter((d) => ["unsupported-field", "unsupported-hidden-element"].includes(d.code))).toEqual([]);
  expect(imported.deck.pageNumbering).toEqual({ enabled: true, start: 0 });
  expect(imported.deck.slides.map((s) => isElementVisible(imported.deck, s, pageNumberElement(s)!))).toEqual([false, true, true]);
  const copy = new Editor(imported.deck);
  const moved = copy.deck.slides[2]!.id;
  expect(copy.transact({ operations: [{ type: "moveSlide", slideId: moved, index: 0 }] }).ok).toBe(true);
  expect(pageNumberElement(copy.deck.slides[0]!)!.text!.paragraphs[0]!.inlines[0]).toMatchObject({ text: "0" });
});

it("全体を無効にしても個別の表示設定と枠を失わない", async () => {
  const e = numbered();
  expect(e.transact({ operations: setPageNumbering(e.deck, { enabled: false }) }).ok).toBe(true);
  const imported = importPptx((await exportPptx(e.deck)).data).deck;
  expect(imported.pageNumbering).toEqual({ enabled: false, start: 0 });
  expect(imported.slides.map((s) => pageNumberElement(s)!.pageNumber!.visible)).toEqual([false, true, true]);
  expect(imported.slides.map((s) => isElementVisible(imported, s, pageNumberElement(s)!))).toEqual([false, false, false]);
  expect(pageNumberElement(imported.slides[1]!)!.frame).toEqual(pageNumberElement(e.deck.slides[1]!)!.frame);
});

it("独自拡張がない外部PPTXでも開始番号とネイティブフィールドを復元する", async () => {
  const parts = unzipSync((await exportPptx(numbered().deck)).data);
  const path = "ppt/presentation.xml";
  parts[path] = strToU8(
    strFromU8(parts[path]!)
      .replace(/<p:extLst>.*?<\/p:extLst>/s, "")
      .replace('firstSlideNum="0"', 'firstSlideNum="10"'),
  );
  const { deck } = importPptx(zipSync(parts));
  expect(deck.pageNumbering).toEqual({ enabled: true, start: 10 });
  expect(pageNumberElement(deck.slides[1]!)!.text!.paragraphs[0]!.inlines[0]).toMatchObject({ text: "11" });
});

it("未対応の日付・文字列混在フィールドを番号枠に誤認せず診断する", async () => {
  const parts = unzipSync((await exportPptx(numbered().deck)).data);
  const first = "ppt/slides/slide1.xml",
    second = "ppt/slides/slide2.xml";
  parts[first] = strToU8(strFromU8(parts[first]!).replace('type="slidenum"', 'type="datetime"'));
  parts[second] = strToU8(strFromU8(parts[second]!).replace("</a:fld>", "</a:fld><a:r><a:t> / 3</a:t></a:r>"));
  const result = importPptx(zipSync(parts));
  expect(pageNumberElement(result.deck.slides[0]!)).toBeUndefined();
  expect(pageNumberElement(result.deck.slides[1]!)).toBeUndefined();
  expect(result.diagnostics.filter((d) => d.code === "unsupported-field")).toHaveLength(2);
});

it.each([undefined, "0", "1"])("マスターの番号枠はhf=%sの明示表示だけを補い、本文の箇条書きを継承しない", async (hf) => {
  const parts = unzipSync((await exportPptx(numbered().deck)).data);
  const masterPath = "ppt/slideMasters/slideMaster1.xml";
  const slot = strFromU8(parts["ppt/slides/slide2.xml"]!)
    .match(/<p:sp>.*?<\/p:sp>/s)![0]
    .replace(/<p:cNvSpPr[^>]*\/>/, "<p:cNvSpPr/>")
    .replace("<p:nvPr/>", '<p:nvPr><p:ph type="sldNum" idx="9"/></p:nvPr>');
  parts[masterPath] = strToU8(
    strFromU8(parts[masterPath]!)
      .replace("</p:spTree>", `${slot}</p:spTree>`)
      .replace("<p:txStyles>", `${hf === undefined ? "" : `<p:hf sldNum="${hf}"/>`}<p:txStyles>`)
      .replace("<p:bodyStyle>", '<p:bodyStyle><a:lvl1pPr><a:buChar char="•"/></a:lvl1pPr>'),
  );
  const slidePath = "ppt/slides/slide3.xml";
  parts[slidePath] = strToU8(strFromU8(parts[slidePath]!).replace(/<p:sp>.*?<\/p:sp>/s, ""));
  const { deck } = importPptx(zipSync(parts));
  expect(deck.slides.map((s) => s.elements.filter((e) => e.type === "shape" && e.pageNumber).length)).toEqual([1, 1, 1]);
  expect(pageNumberElement(deck.slides[2]!)!.pageNumber!.visible).toBe(hf === "1");
  expect(pageNumberElement(deck.slides[2]!)!.text!.paragraphs[0]!.bullet).toEqual({ kind: "none" });
  expect(pageNumberElement(deck.slides[1]!)!.pageNumber!.visible).toBe(true);
});

it.each([undefined, "0", "1"])("スライド自身の番号はマスターの非表示で消さず、スライドのhf=%sに従う", async (hf) => {
  const parts = unzipSync((await exportPptx(numbered().deck)).data);
  const master = "ppt/slideMasters/slideMaster1.xml",
    slide = "ppt/slides/slide2.xml";
  parts[master] = strToU8(strFromU8(parts[master]!).replace("<p:txStyles>", '<p:hf sldNum="0"/><p:txStyles>'));
  parts[slide] = strToU8(
    strFromU8(parts[slide]!)
      .replace(/(<p:cNvSpPr[^>]*\/>)<p:nvPr\/>/, '$1<p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr>')
      .replace("</p:sld>", `${hf === undefined ? "" : `<p:hf sldNum="${hf}"/>`}</p:sld>`),
  );
  const imported = importPptx(zipSync(parts));
  expect(isElementVisible(imported.deck, imported.deck.slides[1]!, pageNumberElement(imported.deck.slides[1]!)!)).toBe(hf !== "0");
  const again = importPptx((await exportPptx(imported.deck)).data);
  expect(isElementVisible(again.deck, again.deck.slides[1]!, pageNumberElement(again.deck.slides[1]!)!)).toBe(hf !== "0");
});

it("emits valid, non-colliding GUIDs across slides, masters, layouts, sections, and drawing groups", async () => {
  const { SlideContext } = await import("./slide.ts");
  const { scopedGuid } = await import("./page-numbering.ts");
  const guidPattern = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

  const { GraphicFrameWriters } = await import("./graphic-frames.ts");
  const { PackageBuilder } = await import("./package.ts");
  const writers = {
    mediaTarget: () => "",
    slideTarget: () => undefined,
    diagnostics: [],
    frames: new GraphicFrameWriters(new PackageBuilder(), [], undefined, "en-US"),
  };
  const groupCtx = new SlideContext(writers, { path: ["elements", "group-1"], guidScope: { scope: "drawing", index: 0 }, rels: [] });
  expect(groupCtx.fieldGuid(2)).toMatch(guidPattern);

  const scopeGuids = [
    scopedGuid("slide", 0, 2),
    scopedGuid("master", 0, 2),
    scopedGuid("layout", 0, 2),
    scopedGuid("section", 0, 2),
    scopedGuid("drawing", 0, 2),
  ];
  for (const id of scopeGuids) expect(id).toMatch(guidPattern);
  expect(new Set(scopeGuids).size).toBe(scopeGuids.length);

  const e = numbered();
  const deck = structuredClone(e.deck);
  deck.sections = [{ id: "sec-1", name: "Intro", slideIds: deck.slides.map((s) => s.id) }];
  const parts = unzipSync((await exportPptx(deck)).data);
  const presXml = strFromU8(parts["ppt/presentation.xml"]!);
  const slide1Xml = strFromU8(parts["ppt/slides/slide1.xml"]!);
  const sectionGuid = presXml.match(/<p14:section[^>]*id="([^"]+)"/)![1]!;
  const slide1Guid = slide1Xml.match(/<a:fld id="([^"]+)"/)![1]!;
  expect(sectionGuid).toMatch(guidPattern);
  expect(slide1Guid).toMatch(guidPattern);
  expect(sectionGuid).not.toBe(slide1Guid);
});

it("shows the slide's number in its own text and keeps the saved text in the layout that the slide reads first", async () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("first"), createSlide("second")];
  const parts = unzipSync((await exportPptx(deck)).data);
  const box = (id: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Page"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Page </a:t></a:r><a:fld id="{00000000-0000-4000-8000-00000000000${id - 89}}" type="slidenum"><a:t>‹#›</a:t></a:fld></a:p></p:txBody></p:sp>`;
  for (const [path, id] of [
    ["ppt/slideLayouts/slideLayout1.xml", 90],
    ["ppt/slides/slide2.xml", 91],
  ] as const)
    parts[path] = strToU8(strFromU8(parts[path]!).replace("</p:spTree>", `${box(id)}</p:spTree>`));
  const result = importPptx(zipSync(parts));
  const text = (el: unknown) => (el as { text: { paragraphs: { inlines: { text?: string }[] }[] } }).text.paragraphs[0]!.inlines;
  expect(text(result.deck.masterLayouts![0]!.elements.at(-1)).map((inline) => inline.text)).toEqual(["Page ", "‹#›"]);
  expect(text(result.deck.slides[1]!.elements.at(-1)).map((inline) => inline.text)).toEqual(["Page ", "2"]);
  expect(result.diagnostics.filter((d) => d.code === "unsupported-field").map((d) => [d.source.part, d.source.slideNumber])).toEqual([
    ["ppt/slideLayouts/slideLayout1.xml", undefined],
    ["ppt/slides/slide2.xml", 2],
  ]);
});
