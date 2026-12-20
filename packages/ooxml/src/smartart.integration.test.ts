import assert from "node:assert/strict";
import { duplicateSlide } from "@ptica/core/engine";
import { Editor, getTextBody } from "@ptica/extension-office/app-api";
import { type GroupElement, setPlainText, validateDeck } from "@ptica/extension-office/model";
import { deleteSmartArtNode, insertSmartArtNode, moveSmartArtNode, readSmartArt, smartArtExtension } from "@ptica/extension-smartart";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";
import { smartArtDeck } from "../examples/smartart-deck.ts";

it.each(["#1", "#12"])("PowerPointが保存時に付けたレイアウトIDの枝番%sを保持して編集・再出力できる", async (suffix) => {
  const files = unzipSync((await exportPptx(smartArtDeck())).data);
  const base = "urn:microsoft.com/office/officeart/2005/8/layout/venn1";
  for (const name of ["data", "layout"]) {
    const path = `ppt/diagrams/${name}1.xml`;
    files[path] = strToU8(strFromU8(files[path]!).replaceAll(base, base + suffix));
  }
  const back = importPptx(zipSync(files));
  expect(back.diagnostics).toEqual([]);
  const group = back.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)?.layoutId).toBe(base + suffix);
  const editor = new Editor(back.deck, { extensions: smartArtExtension.model });
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, group.id, "added", 1, "追加") }).ok).toBe(true);
  const again = importPptx((await exportPptx(editor.deck)).data);
  const restored = again.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(restored)?.nodes).toHaveLength(2);
  expect(readSmartArt(restored)?.layoutId).toBe(base + suffix);
});

it.each(["horzAlign", "vertAlign"])("compositeの%sが中央以外なら、保存済みの図形を保持する", async (type) => {
  const files = unzipSync((await exportPptx(smartArtDeck())).data);
  const path = "ppt/diagrams/layout1.xml";
  files[path] = strToU8(
    strFromU8(files[path]!).replaceAll(
      '<dgm:alg type="composite">',
      `<dgm:alg type="composite"><dgm:param type="${type}" val="${type === "horzAlign" ? "l" : "t"}"/>`,
    ),
  );
  const back = importPptx(zipSync(files));
  const group = back.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)).toBeUndefined();
  expect(group.children).toHaveLength(2);
  expect(back.diagnostics.some((d) => d.code === "unsupported-smartart-layout")).toBe(true);
});

it("SmartArtをネイティブなグラフ・配置・色・スタイル・表示の部品として決定的に出力する", async () => {
  const editor = new Editor(smartArtDeck(), { extensions: smartArtExtension.model });
  expect(validateDeck(editor.deck)).toEqual([]);
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, "diagram", "sales", 1, "営業") }).ok).toBe(true);
  const source = structuredClone(editor.deck);
  expect(loadDocument(officeSdk.saveDocument(editor.deck, {})).deck).toEqual(editor.deck);
  const first = await exportPptx(editor.deck),
    files = unzipSync(first.data);
  expect(first.diagnostics).toEqual([]);
  expect((await exportPptx(editor.deck)).data).toEqual(first.data);
  expect(editor.deck).toEqual(source);
  const slide = strFromU8(files["ppt/slides/slide1.xml"]!);
  expect(slide).toContain("<dgm:relIds");
  expect(slide).not.toContain("<p:grpSp>");
  for (const kind of ["data", "layout", "colors", "style", "drawing"]) expect(files[`ppt/diagrams/${kind}1.xml`]).toBeDefined();
  const model = strFromU8(files["ppt/diagrams/data1.xml"]!);
  expect(strFromU8(files["ppt/diagrams/drawing1.xml"]!)).not.toContain("dsp:nvPr");
  expect(model.match(/type="parOf"/g)).toHaveLength(2);
  expect(model).toContain("営業");
  expect(model).toContain('presName="circle1"');
  // custTがないとPowerPointは編集済みの文字サイズをレイアウトの既定値へ戻す。
  expect(model.match(/custT="1"/g)).toHaveLength(2);
  const back = importPptx(first.data);
  assert.deepEqual(loadDocument(officeSdk.saveDocument(back.deck, {})).deck, back.deck);
  expect(back.diagnostics).toEqual([]);
  expect(validateDeck(back.deck)).toEqual([]);
  const group = back.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)!.nodes).toHaveLength(2);
  const body = getTextBody(back.deck, readSmartArt(group)!.nodes[1]!.textId);
  expect(body.paragraphs[0]!.inlines[0]).toMatchObject({ text: "営業" });
  expect(group.children[2]!.frame).toEqual((source.slides[0]!.elements[0] as GroupElement).children[2]!.frame);
});

it("1項目にまとめたベン図を再取り込みして増やしても表示点のIDを重複させない", async () => {
  const original = smartArtDeck({ collapseSingleNode: true });
  const back = importPptx((await exportPptx(original)).data),
    editor = new Editor(back.deck, { extensions: smartArtExtension.model });
  const group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)!.nodes[0]!.textPresentationId).not.toBe(readSmartArt(group)!.nodes[0]!.shapePresentationId);
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, group.id, "added", 1, "追加") }).ok).toBe(true);
  const output = await exportPptx(editor.deck),
    xml = strFromU8(unzipSync(output.data)["ppt/diagrams/data1.xml"]!);
  const ids = [...xml.matchAll(/\bmodelId="([^"]+)"/g)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(ids.length);
  expect(readSmartArt(importPptx(output.data).deck.slides[0]!.elements[0] as GroupElement)!.nodes).toHaveLength(2);
});

it("再取り込み後も項目の本文・順序・数を編集でき、表示だけのグループにならない", async () => {
  const back = importPptx((await exportPptx(smartArtDeck())).data),
    editor = new Editor(back.deck, { extensions: smartArtExtension.model });
  const group = editor.deck.slides[0]!.elements[0] as GroupElement;
  expect(editor.transact({ operations: insertSmartArtNode(editor.deck, group.id, "added", 1, "新規") }).ok).toBe(true);
  let current = editor.deck.slides[0]!.elements[0] as GroupElement;
  const added = readSmartArt(current)!.nodes[1]!;
  expect(editor.transact({ operations: moveSmartArtNode(editor.deck, group.id, added.modelId, 0) }).ok).toBe(true);
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: added.textId }, "編集した項目") }).ok).toBe(true);
  const again = importPptx((await exportPptx(editor.deck)).data);
  current = again.deck.slides[0]!.elements[0] as GroupElement;
  expect(getTextBody(again.deck, readSmartArt(current)!.nodes[0]!.textId).paragraphs[0]!.inlines[0]).toMatchObject({
    text: "編集した項目",
  });
  expect(editor.transact({ operations: deleteSmartArtNode(editor.deck, group.id, added.modelId) }).ok).toBe(true);
  expect(readSmartArt(importPptx((await exportPptx(editor.deck)).data).deck.slides[0]!.elements[0] as GroupElement)!.nodes).toHaveLength(1);
});

it("表示ノードと本文の回転・反転をネイティブの表示にも保持する", async () => {
  const deck = smartArtDeck(),
    group = deck.slides[0]!.elements[0] as GroupElement;
  group.children[0]!.frame.rot = 5400000;
  group.children[0]!.frame.flipH = true;
  group.children[1]!.frame.flipV = true;
  const output = await exportPptx(deck);
  expect(strFromU8(unzipSync(output.data)["ppt/diagrams/drawing1.xml"]!)).toContain('<dsp:txXfrm flipV="1">');
  const back = importPptx(output.data).deck.slides[0]!.elements[0] as GroupElement;
  expect(back.children[0]!.frame).toMatchObject({ rot: 5400000, flipH: true });
  expect(back.children[1]!.frame.flipV).toBe(true);
});

it("ベン図に対応付けられない装飾があっても、全図形を通常グループとして取り込む", async () => {
  const files = unzipSync((await exportPptx(smartArtDeck())).data);
  const drawing = strFromU8(files["ppt/diagrams/drawing1.xml"]!);
  const decoration = `<dsp:sp modelId="999"><dsp:nvSpPr><dsp:cNvPr id="99" name="追加の装飾"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="300000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></dsp:spPr></dsp:sp>`;
  files["ppt/diagrams/drawing1.xml"] = strToU8(drawing.replace("</dsp:spTree>", `${decoration}</dsp:spTree>`));
  const back = importPptx(zipSync(files));
  const group = back.deck.slides[0]!.elements[0] as GroupElement;
  expect(readSmartArt(group)).toBeUndefined();
  expect(group.children).toHaveLength(3);
  expect(group.children[2]).toMatchObject({ name: "追加の装飾", geometry: "rect", fill: { kind: "solid", color: { value: "FF0000" } } });
  expect(back.diagnostics.map((d) => d.code)).toEqual(["unsupported-smartart-layout"]);
  expect(validateDeck(back.deck)).toEqual([]);
  expect((importPptx((await exportPptx(back.deck)).data).deck.slides[0]!.elements[0] as GroupElement).children).toHaveLength(3);
});

it("複製したスライドのSmartArtに別々のパーツを割り当て、表示パーツの関係を各スライドから解決できる", async () => {
  const editor = new Editor(smartArtDeck(), { extensions: smartArtExtension.model });
  expect(editor.transact({ operations: duplicateSlide(editor.deck, "s") }).ok).toBe(true);
  const exported = await exportPptx(editor.deck);
  const files = unzipSync(exported.data);
  for (const n of [1, 2]) {
    const rels = strFromU8(files[`ppt/slides/_rels/slide${n}.xml.rels`]!);
    const data = strFromU8(files[`ppt/diagrams/data${n}.xml`]!);
    const id = /dataModelExt[^>]* relId="([^"]+)"/.exec(data)?.[1];
    expect(id).toBeTruthy();
    expect(rels).toContain(
      `Id="${id}" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing${n}.xml"`,
    );
  }
  expect(importPptx(exported.data).deck.slides).toHaveLength(2);
});
