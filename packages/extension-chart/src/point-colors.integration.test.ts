// @vitest-environment happy-dom
// The colors of the slices of a pie or doughnut chart, and charts of the older versions of the data.

import {
  type ChartData,
  changeChartKind,
  chartAutoColor,
  chartDataErrors,
  chartFromTsv,
  chartKindErrors,
  drawnChart,
} from "@ptica/drawingml/chart";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { createEmptyDeck, createFrame, createSlide, Editor } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterEach, expect, it } from "vitest";
import { nextFrame, setField } from "../../../tests/fixtures/panel.ts";
import { chartWithData } from "./chart-fields.ts";
import { type ChartElement, createChart } from "./index.ts";

const sdk = createEditorSdk(officeEditorExtension);
const SLIDE_CLIPBOARD = "application/x-ptica-slides";
const editors: StandardEditor[] = [];
afterEach(() => {
  for (const ui of editors.splice(0)) ui.dispose();
  document.body.replaceChildren();
});

const rgb = (value: string) => ({ kind: "rgb", value }) as const;
const theme = (value: "accent1" | "accent2" | "accent3" | "accent6") => ({ kind: "theme", value }) as const;
const pie = (pointColors?: ChartData["series"][number]["pointColors"], rest: Partial<ChartData> = {}): ChartData => ({
  kind: "pie",
  title: "",
  categories: ["A", "B", "C"],
  series: [{ name: "x", values: [1, 2, 3], color: theme("accent1"), ...(pointColors && { pointColors }) }],
  ...rest,
});
const colors = [rgb("112233"), theme("accent6"), rgb("445566")];

function deckWith(data: ChartData, dataVersion = 3) {
  const deck = createEmptyDeck();
  const chart = createChart("c", createFrame(0, 0, 4000000, 3000000), data);
  deck.slides.push(createSlide("s", [{ ...chart, dataVersion }]));
  return deck;
}
const chartOf = (deck: { slides: readonly { elements: readonly unknown[] }[] }, slide = 0) =>
  deck.slides[slide]!.elements[0] as ChartElement;
const fills = (root: ParentNode) =>
  [...root.querySelectorAll('[data-element-id="c"] svg :is(path, circle, rect)')].map((node) => node.getAttribute("fill"));
const drawn = (deck: ReturnType<typeof deckWith>) =>
  fills(sdk.renderSlide(sdk.storeDocument(deck, { validate: false }), "s", { document }).element);

it("takes one color for each category, and a new chart only of a kind with slices", () => {
  for (const kind of ["pie", "doughnut"] as const) {
    const chart = { ...pie(colors), kind };
    expect([chartDataErrors(chart), chartKindErrors(chart)]).toEqual([[], []]);
  }
  expect(chartDataErrors(pie(colors.slice(1)))).toEqual(["Point colors must match the category count."]);
  expect(chartKindErrors({ ...pie(colors), kind: "bar" })).toEqual(["Point colors require a pie or doughnut chart."]);
});

it("keeps the colors in a kind without slices, which does not draw them", () => {
  const bar = changeChartKind(pie(colors), "bar");
  expect(chartDataErrors(bar)).toEqual([]);
  expect(drawnChart(bar).series[0]).not.toHaveProperty("pointColors");
  expect(changeChartKind(bar, "doughnut").series[0]!.pointColors).toEqual(colors);
});

it("keeps the colors by position when the data changes, and gives a new category its automatic color", () => {
  const data = chartFromTsv("項目\tx\nA\t1\nD\t2\nC\t3\nE\t4", "pie");
  expect(chartWithData(pie(colors), data).series[0]!.pointColors).toEqual([...colors, chartAutoColor(3)]);
  expect(chartWithData(pie(colors), chartFromTsv("項目\tx\nA\t1", "pie")).series[0]!.pointColors).toEqual([colors[0]]);
  expect(chartWithData(pie(), data).series[0]).not.toHaveProperty("pointColors");
});

it("draws the slices and their entries in the legend in the colors", () => {
  const [first, second, third] = ["rgb(17 34 51)", "rgb(78 167 46)", "rgb(68 85 102)"];
  expect(drawn(deckWith(pie(colors))).toSorted()).toEqual([first, first, second, second, third, third].toSorted());
});

it.each(["pie", "doughnut"] as const)("writes the colors of a %s chart as data points and reads them back", async (kind) => {
  const data = { ...pie(colors), kind, ...(kind === "doughnut" && { holeSize: 60 }) };
  const { data: file } = await sdk.exportPptx(sdk.storeDocument(deckWith(data)));
  const xml = strFromU8(unzipSync(file)["ppt/charts/chart1.xml"]!);
  expect(
    [...xml.matchAll(/<c:dPt><c:idx val="(\d)"\/><c:spPr><a:solidFill><a:\w+ val="(\w+)"/g)].map(([, i, color]) => [i, color]),
  ).toEqual([
    ["0", "112233"],
    ["1", "accent6"],
    ["2", "445566"],
  ]);
  const { deck, diagnostics } = sdk.importPptx(file);
  expect(diagnostics).toEqual([]);
  expect(chartOf(deck)).toMatchObject({ dataVersion: 3, data });
});

/** Imports the chart after an edit of its XML, as another program would have written it. */
async function imported(data: ChartData, edit: (xml: string) => string) {
  const files = unzipSync((await sdk.exportPptx(sdk.storeDocument(deckWith(data)))).data);
  files["ppt/charts/chart1.xml"] = strToU8(edit(strFromU8(files["ppt/charts/chart1.xml"]!)));
  const { deck, diagnostics } = sdk.importPptx(zipSync(files));
  return { series: chartOf(deck).data.series, codes: diagnostics.map((d) => d.code) };
}
const point = (index: number, spPr: string) => `<c:dPt><c:idx val="${index}"/><c:bubble3D val="0"/><c:spPr>${spPr}</c:spPr></c:dPt>`;
const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';

it("reads the slices without a color of their own as PowerPoint colors them", async () => {
  const points = /<c:dPt>.*<\/c:dPt>/s;
  // One slice was colored by hand, and the others follow the theme.
  const one = await imported(pie(), (xml) => xml.replace(points, point(1, red)));
  expect(one).toEqual({ series: [{ ...pie().series[0], pointColors: [theme("accent1"), rgb("FF0000"), theme("accent3")] }], codes: [] });
  const none = await imported(pie(), (xml) => xml.replace(points, ""));
  expect(none).toEqual({ series: pie().series, codes: [] });
  // The option to vary the colors by slice is off, so all slices have the color of the series.
  const same = await imported(pie(), (xml) =>
    xml.replace(points, point(2, red)).replace('<c:varyColors val="1"/>', '<c:varyColors val="0"/>'),
  );
  expect(same.series[0]!.pointColors).toEqual([theme("accent1"), theme("accent1"), rgb("FF0000")]);
});

it("reports the fills of points that a chart cannot hold", async () => {
  const gradient = await imported(pie(), (xml) =>
    xml.replace(/<c:dPt>.*<\/c:dPt>/s, point(0, "<a:gradFill><a:gsLst/></a:gradFill>") + point(1, red)),
  );
  expect(gradient.codes).toEqual(["unsupported-chart-point"]);
  expect(gradient.series[0]!.pointColors).toEqual([theme("accent1"), rgb("FF0000"), theme("accent3")]);
  const bar = { ...pie(), kind: "bar" as const };
  const invert = '<c:invertIfNegative val="0"/>';
  expect((await imported(bar, (xml) => xml.replace(invert, invert + point(1, red)))).codes).toEqual(["unsupported-chart-point"]);
  const own = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>';
  expect((await imported(bar, (xml) => xml.replace(invert, invert + point(1, own)))).codes).toEqual([]);
});

async function editorWith(deck: ReturnType<typeof deckWith>) {
  const root = document.body.appendChild(document.createElement("div"));
  const ui = new StandardEditor(root, { deck, sdk });
  editors.push(ui);
  await nextFrame();
  return { ui, root };
}

it("lists the items of a pie in place of its series, and changes the color of one", async () => {
  const { ui, root } = await editorWith(deckWith(pie(undefined, { categories: ["A", "", "C"] })));
  ui.canvas.select(["c"]);
  await nextFrame();
  const section = root.querySelector('.pg-inspector [data-section="chart-points"]')!;
  expect(section.querySelector(".pg-section-head")!.textContent).toBe("項目3項目");
  expect(root.querySelector('.pg-inspector [data-section="chart-series"]')).toBeNull();
  const labels = () => [...section.querySelectorAll("input")].map((input) => input.getAttribute("aria-label"));
  expect(labels()).toEqual(["Aの色", "項目2の色", "Cの色"]);
  await setField(root.querySelector<HTMLInputElement>('.pg-inspector [aria-label="項目2の色"]')!, "#ff0000");
  const expected = [chartAutoColor(0), rgb("FF0000"), chartAutoColor(2)];
  expect(chartOf(ui.canvas.editor.deck).data.series[0]!.pointColors).toEqual(expected);
  expect(fills(root.querySelector(".pg-canvas")!)).toContain("rgb(255 0 0)");
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(chartOf(ui.canvas.editor.deck).data.series[0]).not.toHaveProperty("pointColors");
});

it.each([
  ["pie", 1],
  ["doughnut", 1],
  ["bar", 1],
  ["pie", 2],
  ["bar", 2],
] as const)("opens a %s chart of version %i with the same look and the same PPTX", async (kind, version) => {
  const data = { ...pie(version === 2 && kind === "pie" ? colors : undefined), kind };
  const old = deckWith(data, version);
  const current = deckWith(data);
  const opened = new Editor(old, sdk.editorOptions()).deck;
  expect(opened).toEqual(new Editor(current, sdk.editorOptions()).deck);
  expect(chartOf(opened)).toEqual(chartOf(current));
  expect(drawn(opened as typeof old)).toEqual(drawn(current));
  const [before, after] = await Promise.all([old, current].map((deck) => sdk.exportPptx(sdk.storeDocument(deck, { validate: false }))));
  expect(before).toEqual(after);
});

it.each([1, 2])("converts a chart of version %i in a slide that is pasted or taken from a file", async (version) => {
  const source = await editorWith(deckWith(pie()));
  const target = await editorWith(Object.assign(createEmptyDeck(), { slides: [createSlide("t")] }));
  const send = (root: ParentNode, type: "copy" | "paste", clipboardData: DataTransfer) => {
    const thumb = root.querySelector<HTMLElement>(".pg-thumb[data-slide-id]")!;
    thumb.focus();
    thumb.dispatchEvent(new ClipboardEvent(type, { bubbles: true, cancelable: true, clipboardData }));
    return clipboardData;
  };
  // What a window of an older version would have copied, which is also the content of a file.
  const [prefix, content] = send(source.root, "copy", new DataTransfer()).getData(SLIDE_CLIPBOARD).split(":") as [string, string];
  const files = unzipSync(Uint8Array.from(atob(content), (c) => c.charCodeAt(0)));
  const json = strFromU8(files["document.json"]!);
  const older = json.replace('"dataVersion":3', `"dataVersion":${version}`);
  expect(older).not.toBe(json);
  const file = zipSync({ ...files, "document.json": strToU8(older) });
  const copied = new DataTransfer();
  copied.setData(SLIDE_CLIPBOARD, `${prefix}:${btoa(String.fromCharCode(...file))}`);
  send(target.root, "paste", copied);
  expect(target.ui.canvas.insertSlides(sdk.loadDocument(file), ["s"])).toBe(true);
  const { slides } = target.ui.canvas.editor.deck;
  expect(slides.flatMap((slide) => slide.elements)).toMatchObject(Array(2).fill({ dataVersion: 3, data: pie() }));
});
