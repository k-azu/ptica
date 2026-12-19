import { chartFromTsv, createChart } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createGroup, createShape, createSlide } from "@ptica/extension-office/model";
import { exportPptx, importPptx } from "@ptica/extension-office/pptx";
import { createVennDiagram } from "@ptica/extension-smartart";
import { expect, it } from "vitest";
import { exportPptx as exportBasic, importPptx as importBasic } from "./basic.ts";
import { basicDrawing } from "./basic-drawing.ts";
import { readPptx } from "./import/convert.ts";

it("turns diagrams into editable shapes in basic PPTX import and export, and the standard setup keeps them native", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createVennDiagram("v", createFrame(0, 0, 2000000, 2000000), ["甲", "乙"])]));
  const native = exportPptx(deck);
  const imported = importBasic(native.data);
  expect(imported.deck.slides[0]?.elements[0]).toMatchObject({
    type: "group",
    children: Array(4).fill(expect.objectContaining({ type: "shape" })),
  });
  expect(imported.deck.slides[0]?.elements[0]).not.toHaveProperty("binding");
  expect(imported.diagnostics.some((d) => d.code === "smartart-as-shapes")).toBe(true);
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

it("利用側が登録したグループの出力器へ枠と子を渡し、未登録の版は子図形に戻す", () => {
  const deck = createEmptyDeck(),
    group = createGroup("g", [createShape("a", "rect", createFrame(0, 0, 1000, 1000))]);
  group.binding = { extension: "example.group", dataVersion: 1, data: null, elements: { first: "a" } };
  deck.slides.push(createSlide("s", [group]));
  const writer = {
    extension: "example.group",
    dataVersion: 1,
    write: () => ({ uri: "urn:example:group", xml: '<g xmlns="urn:example:group"/>' }),
  };
  const options = { groupFrameWriters: [writer] };
  const out = exportBasic(deck, options);
  expect(out.data).toEqual(exportBasic(deck, options).data);
  expect(
    importBasic(out.data, {
      graphicFrameReaders: [{ uri: "urn:example:group", extension: "example.group", dataVersion: 1, read: () => 42 }],
    }).deck.slides[0]?.elements[0],
  ).toMatchObject({ type: "custom", data: 42 });
  expect(
    exportBasic(deck, { groupFrameWriters: [{ ...writer, dataVersion: 2 }] }).diagnostics.some(
      (d) => d.code === "group-binding-not-exported",
    ),
  ).toBe(true);
  expect(() => exportBasic(deck, { groupFrameWriters: [writer, writer] })).toThrow(/Duplicate/);
});

it("ネイティブ出力の前に登録されたモデルで系列と図解の内容を検証する", () => {
  const deck = createEmptyDeck(),
    diagram = createVennDiagram("v", createFrame(0, 0, 2000000, 2000000), ["甲"]);
  const chart = createChart("c", createFrame(0, 0, 1000000, 1000000), chartFromTsv("項目\t系列\n甲\t1", "line"));
  deck.slides.push(createSlide("s", [chart, diagram]));
  chart.data.series[0]!.values = [];
  expect(() => exportPptx(deck)).toThrow(/extension-data/);
  chart.data.series[0]!.values = [1];
  const text = diagram.children[1]!;
  if (text.type !== "shape") throw new Error("本文図形がありません");
  text.text = null;
  expect(() => exportPptx(deck)).toThrow(/extension-data/);
  expect(
    exportBasic({ ...deck, slides: [createSlide("s", [diagram])] }).diagnostics.some((d) => d.code === "group-binding-not-exported"),
  ).toBe(true);
});
