import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
} from "@ptica/extension-office/model";
import { exportPptx as exportOffice, importPptx as importOffice } from "@ptica/extension-office/pptx";
import { exportPptx, importPptx, type PptxElementReader, type PptxElementWriter } from "@ptica/ooxml";
import { expect, it } from "vitest";

const frame = createFrame(0, 0, 2000000, 1000000);
function fixture(): Deck {
  const deck = createEmptyDeck();
  const item = (id: string) =>
    createShape(id, id === "inside" ? "triangle" : "rect", frame, {
      name: id,
      text: createTextBody([createParagraph([createTextRun(id)])]),
    });
  deck.masters = [{ id: "m", name: "M", background: { kind: "none" }, elements: [item("master-shape")] }];
  deck.masterLayouts = [{ id: "l", masterId: "m", name: "L", background: { kind: "none" }, elements: [item("layout-shape")] }];
  deck.slides.push({ ...createSlide("s", [createGroup("g", [item("inside")]), createTable("table", frame, 1, 1)]), masterLayoutId: "l" });
  return deck;
}
it("標準の書き出しを原本・入れ子・表で再利用し、標準を二度呼んでも同じPPTXになる", () => {
  const deck = fixture(),
    seen: string[] = [];
  const observe: PptxElementWriter[] = [
    {
      type: "shape",
      write(el, ctx) {
        seen.push(el.id);
        expect(ctx.standard()).toBe(ctx.standard());
        return undefined;
      },
    },
    {
      type: "table",
      write(el, ctx) {
        seen.push(el.id);
        return ctx.standard();
      },
    },
  ];
  expect(exportPptx(deck, { elementWriters: observe }).data).toEqual(exportPptx(deck).data);
  expect(seen).toEqual(["master-shape", "layout-shape", "inside", "table"]);
  expect(() => exportPptx(deck, { elementWriters: [observe[0]!, observe[0]!] })).toThrow(/Duplicate/);
});
it("ホストが独自の名前空間を読み、SDKの枠・本文・塗りを受け取り、辞退すると標準処理に戻る", () => {
  const deck = fixture(),
    namespace = "urn:example:shape";
  const writer: PptxElementWriter = {
    type: "shape",
    write(el, c) {
      if (el.id !== "inside") return undefined;
      return c.standard().replace("<p:sp>", '<ex:shape xmlns:ex="urn:example:shape">').replace("</p:sp>", "</ex:shape>");
    },
  };
  const out = exportPptx(deck, { elementWriters: [writer] }).data;
  const reader: PptxElementReader = {
    namespace,
    name: "shape",
    read(_node, ctx) {
      return {
        extension: "example.shape",
        dataVersion: 1,
        data: {
          geometry: ctx.geometry().geometry,
          name: ctx.name,
          width: ctx.frame.cx,
          fill: ctx.fill.kind,
          body: ctx.text()?.paragraphs[0]?.inlines.length ?? 0,
        },
      };
    },
  };
  const elements = importPptx(out, { elementReaders: [reader] }).deck.slides[0]?.elements;
  expect(elements?.[0]).toMatchObject({
    type: "group",
    children: [{ type: "custom", data: { geometry: "triangle", name: "inside", width: frame.cx, fill: "solid", body: 1 } }],
  });
  expect(importPptx(out, { elementReaders: [{ ...reader, read: () => ({ native: "shape" }) }] }).deck.slides[0]?.elements[0]).toMatchObject(
    { type: "group", children: [{ type: "shape", name: "inside" }] },
  );
  const xml = "http://schemas.openxmlformats.org/presentationml/2006/main";
  const source = exportPptx(deck).data;
  expect(importPptx(source, { elementReaders: [{ namespace: xml, name: "sp", read: () => undefined }] }).deck).toEqual(
    importPptx(source).deck,
  );
  expect(() => importPptx(out, { elementReaders: [reader, reader] })).toThrow(/Duplicate/);
  expect(() =>
    importPptx(out, {
      limits: { textCharacters: 16 },
      elementReaders: [{ ...reader, read: () => ({ extension: "example.shape", dataVersion: 1, data: "x".repeat(1000) }) }],
    }),
  ).toThrow(/exceeds the limit/);
});
it("基本の入出力は枠と本文を保って変換を通知し、Officeの入出力は複雑な図形を保持する", () => {
  const deck = fixture();
  deck.slides[0]!.elements.push(createShape("star", "star5", frame, { text: createTextBody([createParagraph([createTextRun("星")])]) }));
  expect(() => exportPptx(deck)).toThrow();
  const out = exportOffice(deck).data;
  const office = importOffice(out),
    basic = importPptx(out);
  expect(office.deck.slides[0]?.elements.at(-1)).toMatchObject({ geometry: "star5" });
  expect(basic.deck.slides[0]?.elements.at(-1)).toMatchObject({
    geometry: "rect",
    frame,
    text: { paragraphs: [{ inlines: [{ text: "星" }] }] },
  });
  expect(basic.diagnostics).toContainEqual(
    expect.objectContaining({ code: "basic-geometry", action: "approximated", source: { slideNumber: 1, part: "ppt/slides/slide1.xml" } }),
  );
  expect(importPptx(exportPptx(basic.deck).data).deck.slides[0]?.elements.at(-1)).toMatchObject({ geometry: "rect" });
});
it.each([
  ["an unclosed tag", "<p:sp><broken"],
  ["an undeclared prefix", '<ex:shape id="1"/>'],
  ["an undefined entity", "<p:sp>&nbsp;</p:sp>"],
])("writes the standard XML and warns when a writer returns XML with %s", (_, broken) => {
  const deck = fixture();
  const writer: PptxElementWriter = { type: "shape", write: (el) => (el.id === "inside" ? broken : undefined) };
  const result = exportPptx(deck, { elementWriters: [writer] });
  expect(result.data).toEqual(exportPptx(deck).data);
  expect(result.diagnostics.filter((d) => d.code === "invalid-element-xml")).toEqual([
    expect.objectContaining({ severity: "warning", path: ["slides", 0, "elements", 0, "children", 0] }),
  ]);
  expect(importPptx(result.data).deck.slides[0]?.elements[0]).toMatchObject({ type: "group", children: [{ name: "inside" }] });
});
