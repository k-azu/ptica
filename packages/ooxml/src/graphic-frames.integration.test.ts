import { chartFromTsv } from "@ptica/extension-chart";
import { ExtensionRegistry } from "@ptica/extension-office/app-api";
import {
  type CustomElement,
  createDeck,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextRun,
  type Deck,
  JsonValue,
} from "@ptica/extension-office/model";
import { DeckValidationError, type PptxGraphicFrameWriter } from "@ptica/ooxml";
import { PML_NS } from "@ptica/ooxml/adapter";
import { chartGraphicFrame } from "@ptica/ooxml/chart";
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { type PptxExportProfile, writePptx } from "./export.ts";
import { openPptxPackage } from "./import/index.ts";

const exportPptx = (deck: Deck, profile: PptxExportProfile = {}) => writePptx(deck, {}, profile);

const extension = "example:bars";
function bars(id: string, tsv: string): CustomElement {
  return {
    type: "custom",
    id,
    name: id,
    role: "none",
    description: "",
    frame: createFrame(80000, 100000, 2000000, 900000),
    extension,
    dataVersion: 1,
    data: tsv,
    references: { assets: {}, elements: {} },
  };
}
const writer: PptxGraphicFrameWriter = {
  extension,
  dataVersion: 1,
  write(element, context) {
    if (typeof element.data !== "string") throw Error("表データがありません");
    return chartGraphicFrame(chartFromTsv(element.data, "bar", element.name), context);
  },
};
const first = bars("first", "項目\t件数\nA\t2\nB\t5");
const second = bars("second", "項目\t件数\nA\t3\nB\t8");
function chartDocument() {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("a", [first]), createSlide("b", [createGroup("g", [second])])];
  return deck;
}

it("登録した拡張を優先して、各スライド・グループに編集可能なグラフとそのブックを決定的に書く", () => {
  const extensions = new ExtensionRegistry({
    elements: [
      {
        id: extension,
        version: 1,
        schema: JsonValue,
        toNative() {
          throw Error("標準要素への変換が呼ばれました");
        },
      },
    ],
  });
  const deck = chartDocument();
  const options = { writers: [writer], extensions };
  const result = exportPptx(deck, options);
  expect(result.data).toEqual(exportPptx(deck, options).data);
  expect(result.diagnostics.map((d) => d.code)).not.toContain("custom-rasterized");
  expect(result.diagnostics.filter((d) => d.code === "chart-layout-approximation")).toHaveLength(2);
  const slides = importPptx(result.data).deck.slides;
  expect(slides[0]!.elements[0]).toMatchObject({
    type: "custom",
    extension: "ptica.chart",
    frame: first.frame,
    data: { kind: "bar", series: [{ values: [2, 5] }] },
  });
  expect(slides[1]!.elements[0]).toMatchObject({
    type: "group",
    children: [{ type: "custom", extension: "ptica.chart", data: { series: [{ values: [3, 8] }] } }],
  });
  const pkg = openPptxPackage(result.data);
  for (const [i, slide] of pkg.slides.entries()) {
    const chart = [...pkg.relationships(slide.part).values()].find((r) => r.type.endsWith("/chart"))!;
    const book = pkg.relationships(chart.target).get("rId1")!;
    expect(book.type).toMatch(/\/package$/);
    const workbook = unzipSync(pkg.archive.read(book.target));
    expect(strFromU8(workbook["xl/worksheets/sheet1.xml"]!)).toContain(`<c r="B3"><v>${i === 0 ? 5 : 8}</v></c>`);
  }
});

it("マスターとレイアウトで各原本が所有するグラフへの関係を保持する", () => {
  const deck = createDeck();
  const master = deck.masters![0]!,
    layout = deck.masterLayouts![0]!;
  master.elements.push(first);
  layout.elements.push(second);
  deck.slides.push({ ...createSlide("s"), masterLayoutId: layout.id });
  const result = exportPptx(deck, { writers: [writer] });
  const pkg = openPptxPackage(result.data);
  for (const surface of ["ppt/slideMasters/slideMaster1.xml", "ppt/slideLayouts/slideLayout1.xml"]) {
    const rel = [...pkg.relationships(surface).values()].find((r) => r.type.endsWith("/chart"))!;
    expect(strFromU8(pkg.archive.read(surface))).toContain(`r:id="${rel.id}"`);
    expect(strFromU8(pkg.archive.read(rel.target))).toContain("<c:barChart>");
  }
});

it("出力登録の重複を拒否し、版の異なる要素は登録済みの通常の変換へ戻す", () => {
  const deck = chartDocument();
  expect(() => exportPptx(deck, { writers: [writer, writer] })).toThrow(/Duplicate/);
  const writers = [{ ...writer, dataVersion: 2 }];
  expect(() => exportPptx(deck, { writers })).toThrow(/unsupported-custom-export/);
  const extensions = new ExtensionRegistry({
    elements: [{ id: extension, version: 1, schema: JsonValue, toNative: (el) => [createShape(el.id, "ellipse", el.frame)] }],
  });
  const result = exportPptx(deck, { writers, extensions });
  expect(importPptx(result.data).deck.slides[0]!.elements[0]?.type).toBe("shape");
  expect(result.diagnostics.map((d) => d.code)).toContain("custom-data-not-exported");
});

it("reports a writer's failure as a DeckValidationError with the element, inside a group too", () => {
  const failing: PptxGraphicFrameWriter = {
    extension,
    dataVersion: 1,
    write() {
      throw new TypeError("The writer cannot convert this data.");
    },
  };
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createGroup("g", [bars("inner", "a\t1"), createShape("box", "rect", createFrame(0, 0, 10, 10))])])];
  const registry = new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] });
  let error: unknown;
  try {
    exportPptx(deck, { extensions: registry, writers: [failing] });
  } catch (e) {
    error = e;
  }
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([
    {
      severity: "error",
      code: "element-export-failed",
      message: "Could not export the element inner (example:bars): The writer cannot convert this data.",
      path: ["slides", 0, "elements", 0, "children", 0],
    },
  ]);
  expect((error as Error).message).toContain("The writer cannot convert this data.");
  expect((error as Error).cause).toBeInstanceOf(TypeError);
});

it("reports a converter's failure as a DeckValidationError with the element, inside a group too", () => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [createGroup("g", [bars("inner", "a\t1"), createShape("box", "rect", createFrame(0, 0, 10, 10))])])];
  const registry = new ExtensionRegistry({
    elements: [
      {
        id: extension,
        version: 1,
        schema: JsonValue,
        toNative() {
          throw new RangeError("The converter cannot convert this data.");
        },
      },
    ],
  });
  let error: unknown;
  try {
    exportPptx(deck, { extensions: registry });
  } catch (e) {
    error = e;
  }
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([
    {
      severity: "error",
      code: "element-export-failed",
      message: "Could not export the element inner (example:bars): The converter cannot convert this data.",
      path: ["slides", 0, "elements", 0, "children", 0],
    },
  ]);
  expect((error as Error).cause).toBeInstanceOf(RangeError);
});

it.each([
  ["graphic data", (): PptxGraphicFrameWriter["write"] => () => ({ uri: "urn:example", xml: "<ex:bars>" })],
  [
    "part",
    (): PptxGraphicFrameWriter["write"] => (_, context) => {
      const id = context.relate("urn:example:part", { directory: "ex", extension: "xml", contentType: "application/xml", data: "<bars>" });
      return { uri: "urn:example", xml: `<ex:bars xmlns:ex="urn:example" r:id="${id}"/>` };
    },
  ],
])("refuses a writer's %s that is not well-formed XML as a DeckValidationError with the element", (_, write) => {
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [bars("inner", "a\t1")])];
  const registry = new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] });
  let error: unknown;
  try {
    exportPptx(deck, { extensions: registry, writers: [{ extension, dataVersion: 1, write: write() }] });
  } catch (e) {
    error = e;
  }
  expect(error).toBeInstanceOf(DeckValidationError);
  expect((error as DeckValidationError).diagnostics).toEqual([
    expect.objectContaining({ severity: "error", code: "element-export-failed", path: ["slides", 0, "elements", 0] }),
  ]);
  expect((error as Error).message).toContain("not well-formed");
});

it("gives a part the relationships of the shapes and text that its writer draws in it", () => {
  const linked = createShape("linked", "rect", createFrame(0, 0, 100, 100), {
    text: createTextBody([createParagraph([createTextRun("a", { link: { url: "https://example.com/" } })])]),
  });
  const deck = createEmptyDeck();
  deck.slides = [createSlide("s", [bars("drawn", "a\t1")])];
  const registry = new ExtensionRegistry({ elements: [{ id: extension, version: 1, schema: JsonValue }] });
  const files = unzipSync(
    exportPptx(deck, {
      extensions: registry,
      writers: [
        {
          extension,
          dataVersion: 1,
          write: (_, context) => {
            const id = context.relate("urn:example:drawing", {
              directory: "ex",
              nameHint: "drawing",
              extension: "xml",
              contentType: "application/xml",
              data: (part) => `<ex:drawing xmlns:ex="urn:example" ${PML_NS}>${part.shape(linked)}</ex:drawing>`,
            });
            return { uri: "urn:example", xml: `<ex:bars xmlns:ex="urn:example" r:id="${id}"/>` };
          },
        },
      ],
    }).data,
  );
  const drawing = strFromU8(files["ppt/ex/drawing1.xml"]!);
  const rels = strFromU8(files["ppt/ex/_rels/drawing1.xml.rels"]!);
  const id = drawing.match(/<a:hlinkClick r:id="([^"]+)"/)![1];
  expect(rels).toContain(
    `Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"`,
  );
  expect(strFromU8(files["ppt/slides/_rels/slide1.xml.rels"]!)).not.toContain("hyperlink");
});
