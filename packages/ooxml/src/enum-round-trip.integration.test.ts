// Every value of each document enum that PPTX stores survives export and import. The values come from the document
// schema, so a value added there without a mapping fails here.
import { Bullet, Fill, Line, LineEnd, Paragraph, TabStop, TextBody, TextStyle } from "@ptica/core/schema";
import { ColorTransform, ThemeColorName } from "@ptica/drawingml";
import { ChartData, chartLabelPosition } from "@ptica/drawingml/chart";
import { GradientFill } from "@ptica/drawingml/paint";
import { chartFromTsv, createChart } from "@ptica/extension-chart";
import {
  type Color,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createShape,
  createSlide,
  createTable,
  createTextBody,
  createTextRun,
  type Deck,
  type ShapeElement,
  type SlideElement,
  type TableElement,
} from "@ptica/extension-office/model";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { exportPptx, importPptx } from "../../../tests/fixtures/office-sdk.ts";
import { columnName, columnNumber } from "./chart-workbook.ts";

type Literals<T> = { anyOf: readonly { const: T }[] } | { enum: readonly T[] };
const values = <T>(schema: Literals<T>): readonly T[] => ("enum" in schema ? schema.enum : schema.anyOf.map((s) => s.const));

const frame = createFrame(0, 0, 2000000, 1000000);
const IMAGE = new Uint8Array(
  Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=", "base64"),
);

async function roundTrip(elements: SlideElement[], change: (deck: Deck) => void = () => {}): Promise<SlideElement[]> {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", elements));
  change(deck);
  const { deck: imported } = importPptx((await exportPptx(deck, { resolveAsset: () => IMAGE })).data);
  return imported.slides[0]!.elements;
}
const shapes = (elements: SlideElement[]) => elements as ShapeElement[];
const text = (style: Partial<Parameters<typeof createTextRun>[1]> = {}) =>
  createTextBody([createParagraph([createTextRun("Text", style)])]);

describe("text", () => {
  it("keeps each anchor, alignment and tab alignment", async () => {
    const anchors = values(TextBody.properties.anchor);
    const aligns = values(Paragraph.properties.align);
    const tabs = values(TabStop.properties.align);
    const body = createTextBody(
      aligns.map((align, i) => ({
        ...createParagraph([createTextRun(`P${i}`)]),
        align,
        tabs: tabs.map((tab, j) => ({ position: 457200 * (j + 1), align: tab })),
      })),
    );
    const result = shapes(
      await roundTrip([
        ...anchors.map((anchor, i) => createShape(`a${i}`, "rect", frame, { text: { ...text(), anchor } })),
        createShape("p", "rect", frame, { text: body }),
      ]),
    );
    expect(result.slice(0, anchors.length).map((s) => s.text!.anchor)).toEqual(anchors);
    const paragraphs = result.at(-1)!.text!.paragraphs;
    expect(paragraphs.map((p) => p.align)).toEqual(aligns);
    expect(paragraphs[0]!.tabs!.map((t) => t.align)).toEqual(tabs);
  });

  it("keeps each underline, strike, theme font and text direction", async () => {
    const underlines = values(TextStyle.properties.underline);
    const themeFonts = values(TextStyle.properties.fonts.properties.latin.anyOf[0].properties.value);
    const directions = values(TextBody.properties.vertical);
    const runs: [string, Parameters<typeof createTextRun>[1]][] = [
      ...underlines.map((underline) => [underline, { underline }] as [string, Parameters<typeof createTextRun>[1]]),
      ...[true, false].map((strike) => [String(strike), { strike }] as [string, Parameters<typeof createTextRun>[1]]),
      ...themeFonts.map(
        (value) =>
          [value, { fonts: { latin: { kind: "theme", value }, eastAsian: { kind: "theme", value } } }] as [
            string,
            Parameters<typeof createTextRun>[1],
          ],
      ),
    ];
    const result = shapes(
      await roundTrip([
        createShape("runs", "rect", frame, {
          text: createTextBody([createParagraph(runs.map(([label, style]) => createTextRun(label, style)))]),
        }),
        ...directions.map((vertical, i) => createShape(`v${i}`, "rect", frame, { text: { ...text(), vertical } })),
      ]),
    );
    const styles = result[0]!.text!.paragraphs[0]!.inlines.map((inline) => inline.style);
    expect(styles.slice(0, underlines.length).map((s) => s.underline)).toEqual(underlines);
    expect(styles.slice(underlines.length, underlines.length + 2).map((s) => s.strike)).toEqual([true, false]);
    expect(styles.slice(underlines.length + 2).map((s) => s.fonts)).toEqual(
      themeFonts.map((value) => ({ latin: { kind: "theme", value }, eastAsian: { kind: "theme", value } })),
    );
    expect(result.slice(1).map((s) => s.text!.vertical)).toEqual(directions);
  });

  it("keeps each numbering scheme", async () => {
    const schemes = values(Bullet.anyOf[2].properties.scheme);
    const body = createTextBody(
      schemes.map((scheme, level) => ({
        ...createParagraph([createTextRun(scheme)]),
        level,
        bullet: { kind: "number", scheme, startAt: 1 },
      })),
    );
    const [shape] = shapes(await roundTrip([createShape("numbers", "rect", frame, { text: body })]));
    expect(shape!.text!.paragraphs.map((p) => p.bullet.kind === "number" && p.bullet.scheme)).toEqual(schemes);
  });

  it("keeps each table cell anchor", async () => {
    const anchors = values(TextBody.properties.anchor);
    const table = createTable("t", createFrame(0, 0, 3000000, 1000000), 1, anchors.length);
    for (const [i, anchor] of anchors.entries()) table.cells[i]!.text.anchor = anchor;
    const [result] = (await roundTrip([table])) as TableElement[];
    expect(result!.cells.map((cell) => cell.text.anchor)).toEqual(anchors);
  });
});

describe("lines and colors", () => {
  it("keeps each dash, line end type, width and length", async () => {
    const dashes = values(Line.anyOf[1].properties.dash);
    const types = values(LineEnd.properties.type);
    const sizes = values(LineEnd.properties.width);
    const ends = types.flatMap((type) => sizes.map((size, i) => ({ type, width: size, length: sizes[(i + 1) % sizes.length]! })));
    const line = { kind: "solid" as const, color: { kind: "rgb" as const, value: "000000" }, width: 12700 };
    const result = shapes(
      await roundTrip([
        ...dashes.map((dash, i) => createShape(`d${i}`, "rect", frame, { line: { ...line, dash, headEnd: ends[0]!, tailEnd: ends[0]! } })),
        ...ends.map((end, i) =>
          createShape(`e${i}`, "rect", frame, { line: { ...line, dash: "solid", headEnd: end, tailEnd: ends.at(-1 - i)! } }),
        ),
      ]),
    );
    const solid = (s: ShapeElement) => (s.line.kind === "solid" ? s.line : undefined);
    expect(result.slice(0, dashes.length).map((s) => solid(s)?.dash)).toEqual(dashes);
    expect(result.slice(dashes.length).map((s) => [solid(s)?.headEnd, solid(s)?.tailEnd])).toEqual(
      ends.map((end, i) => [end, ends.at(-1 - i)]),
    );
  });

  it("keeps each theme color and color transform", async () => {
    const names = values(ThemeColorName);
    const transforms = values(ColorTransform.properties.kind).map((kind) => ({
      kind,
      value: ["comp", "inv", "gray", "gamma", "invGamma"].includes(kind) ? 0 : kind.startsWith("hue") ? 600000 : 50000,
    }));
    const colors: Color[] = [...names.map((value): Color => ({ kind: "theme", value })), { kind: "theme", value: "accent1", transforms }];
    const result = shapes(
      await roundTrip(colors.map((color, i) => createShape(`c${i}`, "rect", frame, { fill: { kind: "solid", color } }))),
    );
    expect(result.map((s) => s.fill.kind === "solid" && s.fill.color)).toEqual(colors);
  });
});

describe("fills", () => {
  const stops = [
    { position: 0, color: { kind: "rgb" as const, value: "FF0000" } },
    { position: 100000, color: { kind: "rgb" as const, value: "0000FF" } },
  ];
  const focus = { left: 50000, top: 50000, right: 50000, bottom: 50000 };

  it("keeps each gradient path and flip", async () => {
    const paths = values(GradientFill.properties.path.properties.kind);
    const flips = values(GradientFill.properties.flip).filter((flip) => flip !== "none");
    const gradients = [
      ...paths.map((kind) => ({ kind: "gradient" as const, angle: 0, scaled: false, stops, path: { kind, focus } })),
      ...flips.map((flip) => ({ kind: "gradient" as const, angle: 0, scaled: false, stops, flip })),
    ];
    const result = shapes(await roundTrip(gradients.map((fill, i) => createShape(`g${i}`, "rect", frame, { fill }))));
    expect(result.map((s) => s.fill)).toEqual(gradients);
  });

  it("keeps each pattern and image tile alignment and flip", async () => {
    const patterns = values(Fill.anyOf[3].properties.preset);
    const tile = Fill.anyOf[4].properties.tile;
    const alignments = values(tile.properties.alignment);
    const flips = values(tile.properties.flip);
    const black = { kind: "rgb" as const, value: "000000" };
    const fills = [
      ...patterns.map((preset) => ({
        kind: "pattern" as const,
        preset,
        foreground: black,
        background: { kind: "rgb" as const, value: "FFFFFF" },
      })),
      ...alignments.map((alignment, i) => ({
        kind: "image" as const,
        assetId: "image",
        crop: { left: 0, top: 0, right: 0, bottom: 0 },
        tile: { x: 0, y: 0, scaleX: 100000, scaleY: 100000, alignment, flip: flips[i % flips.length]! },
      })),
    ];
    const result = shapes(
      await roundTrip(
        fills.map((fill, i) => createShape(`f${i}`, "rect", frame, { fill })),
        (deck) =>
          deck.assets.push({ id: "image", kind: "image", mimeType: "image/png", uri: "asset:image", pixelWidth: 1, pixelHeight: 1 }),
      ),
    );
    expect(result.map((s) => (s.fill.kind === "image" ? { ...s.fill, assetId: "image" } : s.fill))).toEqual(fills);
  });
});

describe("charts", () => {
  let charts = 0;
  const chart = (kind: ChartData["kind"], change: (data: ChartData) => void) => {
    const data = chartFromTsv("Item\tA\tB\nX\t1\t2\nY\t3\t4", kind, "");
    change(data);
    return createChart(`chart${++charts}`, frame, data);
  };
  const dataOf = (el: SlideElement) => (el.type === "custom" ? (el.data as ChartData) : undefined);

  it("keeps each data label position", async () => {
    const cases = values(ChartData.properties.dataLabels.properties.position).map((position) => {
      const kind = (["bar", "line"] as const).find((k) =>
        (k === "bar" ? ["center", "insideEnd", "insideBase", "outsideEnd"] : ["right", "above", "below", "left"]).includes(position),
      )!;
      return { kind, position };
    });
    const result = await roundTrip(
      cases.map(({ kind, position }) =>
        chart(kind, (data) => (data.dataLabels = { value: true, category: false, percent: false, position })),
      ),
    );
    // Import leaves out the default position of a chart kind, which is the one that applies.
    expect(result.map((el) => chartLabelPosition(dataOf(el)!, dataOf(el)!.kind))).toEqual(cases.map((c) => c.position));
  });

  it("keeps each legend position", async () => {
    const legends = values(ChartData.properties.legend);
    const result = await roundTrip(legends.map((legend) => chart("bar", (data) => (data.legend = legend))));
    expect(result.map((el) => dataOf(el)?.legend ?? "bottom")).toEqual(legends);
  });

  it("names and numbers each sheet column the same way", () => {
    for (let number = 1; number <= 16384; number++) expect(columnNumber(columnName(number))).toBe(number);
    expect([1, 26, 27, 52, 703, 16384].map(columnName)).toEqual(["A", "Z", "AA", "AZ", "AAA", "XFD"]);
  });
});

describe("values that the document cannot hold", () => {
  // Export a deck, then replace what export wrote in a part with a value no table has.
  async function reimport(elements: SlideElement[], part: RegExp, written: string, unknown: string) {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", elements));
    const parts = unzipSync((await exportPptx(deck)).data);
    const names = Object.keys(parts).filter((name) => part.test(name));
    for (const name of names) parts[name] = strToU8(strFromU8(parts[name]!).replaceAll(written, unknown));
    expect(names).not.toEqual([]);
    return importPptx(zipSync(parts));
  }

  it("reads an alignment named like an Object.prototype key as an unknown alignment", async () => {
    const body = createTextBody([
      { ...createParagraph([createTextRun("T")]), align: "center", tabs: [{ position: 457200, align: "center" }] },
    ]);
    const { deck, diagnostics } = await reimport(
      [createShape("a", "rect", frame, { text: body })],
      /slides\/slide1\.xml$/,
      'algn="ctr"',
      'algn="constructor"',
    );
    const paragraph = (deck.slides[0]!.elements[0] as ShapeElement).text!.paragraphs[0]!;
    expect([paragraph.align, paragraph.tabs?.[0]?.align]).toEqual(["left", "left"]);
    expect(diagnostics.map((d) => d.code)).toContain("unsupported-paragraph");
  });

  it("reads a legend position named like an Object.prototype key as an unknown position", async () => {
    const data = chartFromTsv("Item\tA\nX\t1", "bar", "");
    data.legend = "top";
    const { deck } = await reimport(
      [createChart("c", frame, data)],
      /charts\/chart\d+\.xml$/,
      '<c:legendPos val="t"/>',
      '<c:legendPos val="constructor"/>',
    );
    expect((deck.slides[0]!.elements[0]!.type === "custom" && (deck.slides[0]!.elements[0]!.data as ChartData).legend) || undefined).toBe(
      "right",
    );
  });
});
