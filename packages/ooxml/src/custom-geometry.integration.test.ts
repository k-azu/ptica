import { loadDocument, saveDocument } from "@ptica/extension-office/document";
import {
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  moveCustomGeometryVertex,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { exportPptx, exportPptxParts, importPptx } from "@ptica/extension-office/pptx";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";

it("原本の曲線・ガイド・接続点・文字領域を保持し、制御点編集後も自由形状で出力する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createShape("curve", "rect", createFrame(0, 0, 2000000, 1000000))]));
  const parts = exportPptxParts(deck).data;
  const custom =
    '<a:custGeom><a:avLst/><a:gdLst><a:gd name="margin" fmla="*/ w 1 4"/></a:gdLst><a:ahLst/><a:cxnLst><a:cxn ang="3cd4"><a:pos x="hc" y="t"/></a:cxn></a:cxnLst><a:rect l="margin" t="t" r="r" b="b"/><a:pathLst><a:path w="100" h="100" fill="norm" stroke="1"><a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:cubicBezTo><a:pt x="0" y="0"/><a:pt x="100" y="0"/><a:pt x="100" y="100"/></a:cubicBezTo><a:quadBezTo><a:pt x="50" y="50"/><a:pt x="0" y="100"/></a:quadBezTo><a:close/></a:path></a:pathLst></a:custGeom>';
  parts.set("ppt/slides/slide1.xml", String(parts.get("ppt/slides/slide1.xml")).replace(/<a:prstGeom[^>]*>[\s\S]*?<\/a:prstGeom>/, custom));
  const original = zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  const imported = importPptx(original);
  const shape = imported.deck.slides[0]!.elements[0] as ShapeElement;
  expect(imported.diagnostics).toEqual([]);
  expect(shape.customGeometry).toMatchObject({
    guides: [["margin", "*/ w 1 4"]],
    connections: [["hc", "t", "3cd4"]],
    rect: ["margin", "t", "r", "b"],
  });
  expect(shape.customGeometry!.paths[0]!.commands).toEqual([
    ["moveTo", "0", "100"],
    ["cubicBezTo", "0", "0", "100", "0", "100", "100"],
    ["quadBezTo", "50", "50", "0", "100"],
    ["close"],
  ]);
  const saved = loadDocument(saveDocument(imported.deck, imported.images));
  expect(saved.deck).toEqual(imported.deck);
  const editor = new Editor(imported.deck);
  expect(editor.transact({ operations: moveCustomGeometryVertex(shape, 1, { x: 800001, y: 100001 }) }).ok).toBe(true);
  const exported = exportPptx(editor.deck);
  expect(exported.data).toEqual(exportPptx(editor.deck).data);
  const again = importPptx(exported.data);
  expect(again.diagnostics).toEqual([]);
  expect((again.deck.slides[0]!.elements[0] as ShapeElement).customGeometry).toEqual(
    (editor.deck.slides[0]!.elements[0] as ShapeElement).customGeometry,
  );
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(imported.deck);
});
