import { chartFromTsv, createChart } from "@ptica/extension-chart";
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
} from "@ptica/extension-office/model";
import { createVennDiagram } from "@ptica/extension-smartart";
import { expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { exportPptx as exportBasic, importPptx as importBasic } from "./basic.ts";
import { basicDrawing } from "./basic-drawing.ts";
import { readPptx } from "./import/convert.ts";

it("turns diagrams into editable shapes in basic PPTX import and export, and the standard setup keeps them native", async () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createVennDiagram("v", createFrame(0, 0, 2000000, 2000000), ["甲", "乙"])]));
  const native = await exportPptx(deck);
  const imported = importBasic(native.data);
  expect(imported.deck.slides[0]?.elements[0]).toMatchObject({
    type: "group",
    children: Array(4).fill(expect.objectContaining({ type: "shape" })),
  });
  expect(imported.deck.slides[0]?.elements[0]).not.toHaveProperty("binding");
  expect(imported.diagnostics.some((d) => d.code === "unsupported-smartart-layout")).toBe(true);
  const rebound = readPptx(
    native.data,
    {},
    {
      projectDrawing: basicDrawing,
      diagramBindingReader: {
        extension: "test.diagram",
        dataVersion: 3,
        read(_source, ctx) {
          return { data: ctx.childIds.length, elements: { first: ctx.childIds[0]! } };
        },
      },
    },
  );
  expect(rebound.deck.slides[0]?.elements[0]).toMatchObject({
    type: "group",
    binding: { extension: "test.diagram", dataVersion: 3, data: 4 },
  });
  const basic = exportBasic(deck);
  expect(basic.diagnostics.some((d) => d.code === "group-binding-not-exported")).toBe(true);
  expect(importPptx(basic.data).deck.slides[0]?.elements[0]).not.toHaveProperty("binding");
  expect(importPptx(native.data).deck.slides[0]?.elements[0]).toHaveProperty("binding.extension", "ptica.smartArt");
});

it("ネイティブ出力の前に登録されたモデルで系列と図解の内容を検証する", async () => {
  const deck = createEmptyDeck(),
    diagram = createVennDiagram("v", createFrame(0, 0, 2000000, 2000000), ["甲"]);
  const chart = createChart("c", createFrame(0, 0, 1000000, 1000000), chartFromTsv("項目\t系列\n甲\t1", "line"));
  deck.slides.push(createSlide("s", [chart, diagram]));
  chart.data.series[0]!.values = [];
  await expect(exportPptx(deck)).rejects.toThrow(/extension-data/);
  chart.data.series[0]!.values = [1];
  const text = diagram.children[1]!;
  if (text.type !== "shape") throw new Error("本文図形がありません");
  text.text = null;
  await expect(exportPptx(deck)).rejects.toThrow(/extension-data/);
  expect(
    exportBasic({ ...deck, slides: [createSlide("s", [diagram])] }).diagnostics.some((d) => d.code === "group-binding-not-exported"),
  ).toBe(true);
});

it("基本の入出力は枠と本文を保って変換を通知し、Officeの入出力は複雑な図形を保持する", async () => {
  const frame = createFrame(0, 0, 2000000, 1000000);
  const item = (id: string) =>
    createShape(id, id === "inside" ? "triangle" : "rect", frame, {
      name: id,
      text: createTextBody([createParagraph([createTextRun(id)])]),
    });
  const deck = createEmptyDeck();
  deck.masters = [{ id: "m", name: "M", background: { kind: "none" }, elements: [item("master-shape")] }];
  deck.masterLayouts = [{ id: "l", masterId: "m", name: "L", background: { kind: "none" }, elements: [item("layout-shape")] }];
  deck.slides.push({ ...createSlide("s", [createGroup("g", [item("inside")]), createTable("table", frame, 1, 1)]), masterLayoutId: "l" });
  deck.slides[0]!.elements.push(createShape("star", "star5", frame, { text: createTextBody([createParagraph([createTextRun("星")])]) }));
  expect(() => exportBasic(deck)).toThrow(/basic-geometry/);
  const out = (await exportPptx(deck)).data;
  const office = importPptx(out),
    basic = importBasic(out);
  expect(office.deck.slides[0]?.elements.at(-1)).toMatchObject({ geometry: "star5" });
  expect(basic.deck.slides[0]?.elements.at(-1)).toMatchObject({
    geometry: "rect",
    frame,
    text: { paragraphs: [{ inlines: [{ text: "星" }] }] },
  });
  expect(basic.diagnostics).toContainEqual(
    expect.objectContaining({ code: "basic-geometry", action: "approximated", source: { slideNumber: 1, part: "ppt/slides/slide1.xml" } }),
  );
  expect(importBasic(exportBasic(basic.deck).data).deck.slides[0]?.elements.at(-1)).toMatchObject({ geometry: "rect" });
});
