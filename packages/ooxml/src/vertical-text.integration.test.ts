import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type ShapeElement,
  type TableElement,
} from "@ptica/extension-office/model";
import { strToU8, zipSync } from "fflate";
import { expect, it } from "vitest";
import { exportPptx, exportPptxParts, importPptx, loadDocument, officeSdk } from "../../../tests/fixtures/office-sdk.ts";

const modes = ["horz", "vert", "vert270", "eaVert", "wordArtVert", "mongolianVert", "wordArtVertRtl"] as const;
it.each(modes)("原本の文字方向%sを図形・表で保持し、編集・Undo・再出力できる", async (vertical) => {
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("縦書きABC")])]);
  deck.slides.push(
    createSlide("s", [
      createTextBox("text", createFrame(0, 0, 2000000, 3000000), body),
      createTable("table", createFrame(3000000, 0, 2000000, 3000000), 1, 1),
    ]),
  );
  const parts = (await exportPptxParts(deck)).data;
  const xml = String(parts.get("ppt/slides/slide1.xml"))
    .replace(/<a:bodyPr\b/, `<a:bodyPr vert="${vertical}"`)
    .replace(/<a:tcPr\b/, `<a:tcPr vert="${vertical}"`);
  parts.set("ppt/slides/slide1.xml", xml);
  const input = zipSync(Object.fromEntries([...parts].map(([k, v]) => [k, typeof v === "string" ? strToU8(v) : v])));
  const original = importPptx(input);
  const bodies = (result: typeof original.deck) => [
    (result.slides[0]!.elements[0] as ShapeElement).text!,
    (result.slides[0]!.elements[1] as TableElement).cells[0]!.text,
  ];
  expect(original.diagnostics).toEqual([]);
  for (const b of bodies(original.deck)) expect(b).toMatchObject({ vertical });
  expect(loadDocument(officeSdk.saveDocument(original.deck, {})).deck).toEqual(original.deck);
  const editor = new Editor(original.deck),
    shape = original.deck.slides[0]!.elements[0]!;
  expect(
    editor.transact({
      operations: [{ type: "setTextBodyProps", elementId: shape.id, props: { vertical: vertical === "eaVert" ? "horz" : "eaVert" } }],
    }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(original.deck);
  const exported = await exportPptx(editor.deck);
  expect(exported.diagnostics).toEqual([]);
  expect(exported.data).toEqual((await exportPptx(editor.deck)).data);
  expect(bodies(importPptx(exported.data).deck)).toEqual(bodies(original.deck));
});
it("縦書きのマスターを継承し、個別に横書きへ戻す指定も往復後に保持する", async () => {
  const deck = createEmptyDeck();
  const master = createTextBox(
    "master-text",
    createFrame(0, 0, 2000000, 3000000),
    createTextBody([createParagraph([createTextRun("本文")])], { vertical: "eaVert" }),
    { placeholder: { kind: "body" } },
  );
  const layout = structuredClone(master);
  layout.id = "layout-text";
  layout.placeholder!.sourceId = master.id;
  const text = structuredClone(layout);
  text.id = "text";
  text.placeholder!.sourceId = layout.id;
  deck.masters = [{ id: "master", name: "原本", background: { kind: "none" }, elements: [master] }];
  deck.masterLayouts = [{ id: "layout", masterId: "master", name: "配置", background: { kind: "none" }, elements: [layout] }];
  deck.slides = [{ ...createSlide("s", [text]), masterLayoutId: "layout" }];
  const inherited = importPptx((await exportPptx(deck)).data);
  expect(inherited.diagnostics).toEqual([]);
  const body = inherited.deck.slides[0]!.elements[0] as ShapeElement;
  expect(body.text!.vertical).toBe("eaVert");
  const editor = new Editor(inherited.deck),
    before = editor.deck;
  expect(editor.transact({ operations: [{ type: "setTextBodyProps", elementId: body.id, props: { vertical: null } }] }).ok).toBe(true);
  const horizontal = importPptx((await exportPptx(editor.deck)).data);
  expect((horizontal.deck.slides[0]!.elements[0] as ShapeElement).text!.vertical).toBe("horz");
  expect((horizontal.deck.masterLayouts![0]!.elements[0] as ShapeElement).text!.vertical).toBe("eaVert");
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});
