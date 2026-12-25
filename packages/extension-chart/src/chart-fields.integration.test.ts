// @vitest-environment happy-dom

import { drawnChart } from "@ptica/drawingml/chart";
import { createEditorSdk, StandardEditor } from "@ptica/editor-ui";
import { insertionFrame } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createSlide, points } from "@ptica/extension-office/model";
import { officeEditorExtension } from "@ptica/extension-office/ui";
import { afterEach, expect, it } from "vitest";
import { nextFrame as frame, openPopover, setField } from "../../../tests/fixtures/panel.ts";
import { CHART_ID, type ChartElement, createChart } from "./index.ts";

let ui: StandardEditor;
afterEach(() => {
  ui?.dispose();
  document.body.replaceChildren();
});
const field = (root: ParentNode, label: string) =>
  root.querySelector<HTMLInputElement>(`:is(.pg-inspector, .pg-fields-popover) [aria-label="${label}"]`)!;
async function change(root: ParentNode, label: string, value: string | boolean) {
  const node = field(root, label);
  expect(node, label).not.toBeNull();
  await setField(node, value);
}
/** The field that says what the labels show, of the chart or of a series. */
const labelsField = (root: ParentNode, label = "ラベル") =>
  root.querySelector<HTMLButtonElement>(`.pg-inspector [data-field-key="labels"][title="${label}"]`)!;
type Data = ChartElement["data"];
const color = { kind: "theme", value: "accent1" } as const;
/** An editor with a chart that is selected. */
async function chartEditor(data: Data) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createChart("c", createFrame(0, 0, 4000000, 3000000), data)]));
  const root = document.body.appendChild(document.createElement("div"));
  ui = new StandardEditor(root, { deck, sdk: createEditorSdk(officeEditorExtension) });
  ui.canvas.select(["c"]);
  await frame();
  return { root, chart: () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data };
}
const bars = (names: readonly string[], rest: Partial<Data> = {}): Data => ({
  kind: "bar",
  title: "",
  categories: ["A", "B"],
  series: names.map((name, i) => ({ name, values: [i + 1, i + 2], color })),
  ...rest,
});

it("inserts a chart of the chosen kind through create at its size, adding the first slide of an empty document, and opens its data", async () => {
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck: createEmptyDeck(),
    sdk: createEditorSdk(officeEditorExtension),
  });
  root.querySelector<HTMLButtonElement>('.pg-toolbar [aria-label="グラフを挿入"]')!.click();
  const kinds = [...root.querySelectorAll<HTMLElement>(".pg-insert-popover [role=option]")];
  expect(kinds.map((kind) => kind.textContent)).toEqual(["棒", "折れ線", "円", "面", "散布図", "ドーナツ"]);
  kinds[1]!.click();
  const deck = ui.canvas.editor.deck;
  const [chart] = deck.slides.flatMap((slide) => slide.elements) as ChartElement[];
  expect(deck.slides).toHaveLength(1);
  expect(chart).toMatchObject({
    extension: CHART_ID,
    name: "グラフ",
    frame: insertionFrame(deck.slideSize, { aspectRatio: 1.6, defaultWidth: points(400) }),
    data: { kind: "line" },
  });
  expect(ui.canvas.state.selection).toEqual([chart!.id]);
  await frame();
  expect(root.querySelector(".pg-data-area")!.contains(document.activeElement)).toBe(true);
});

it("gives one series labels of its own, hides them, and goes back to those of the chart", async () => {
  const { root, chart } = await chartEditor(bars(["甲", "乙"]));
  // The Office bundle includes the chart renderers; without them the chart shows as an unsupported element.
  expect(root.querySelector('.cx-element[data-element-id="c"] svg')).not.toBeNull();
  expect(root.textContent).not.toContain("未対応の要素");
  expect([labelsField(root), labelsField(root, "甲のラベル")].map((node) => node.textContent)).toEqual(["なし", "グラフと同じ"]);
  labelsField(root).click();
  await change(root, "ラベルに値を出す", true);
  labelsField(root, "甲のラベル").click();
  await change(root, "甲のラベルに系列名を出す", true);
  await change(root, "甲のラベルの区切り", "|");
  expect(chart().series[0]!.dataLabels).toEqual({ value: true, category: false, percent: false, seriesName: true, separator: "|" });
  expect(chart().dataLabels).toEqual({ value: true, category: false, percent: false });
  expect(labelsField(root, "甲のラベル").textContent).toBe("値、系列名");
  labelsField(root, "乙のラベル").click();
  await change(root, "乙のラベルに値を出す", false);
  expect(chart().series[1]!.dataLabels).toBeNull();
  expect(labelsField(root, "乙のラベル").textContent).toBe("なし");
  await change(root, "乙のラベルをグラフと同じにする", true);
  expect(chart().series[1]).not.toHaveProperty("dataLabels");
  expect(ui.canvas.editor.undo()?.ok).toBe(true);
  expect(chart().series[1]!.dataLabels).toBeNull();
});

it("takes the axes away and brings them back in one step, and shows that only some of them are there", async () => {
  const { root, chart } = await chartEditor(bars(["甲"], { valueAxis: { title: "件数" } }));
  await change(root, "軸を出す", false);
  expect([chart().categoryAxis, chart().valueAxis]).toEqual([{ hidden: true }, { title: "件数", hidden: true }]);
  ui.canvas.undo();
  await frame();
  expect(field(root, "軸を出す").checked).toBe(true);
  await change(root, "軸を出す", false);
  await change(root, "目盛り線", false);
  expect(chart().valueAxis).toEqual({ title: "件数", hidden: true, gridlines: false });
  await change(root, "軸を出す", true);
  expect(chart()).toEqual({ ...bars(["甲"]), valueAxis: { title: "件数", gridlines: false } });
  root.querySelector<HTMLButtonElement>('[data-section="chart-axes"] .pg-section-head')!.click();
  await change(root, "縦の軸を出す", false);
  expect(field(root, "軸を出す").indeterminate).toBe(true);
  await change(root, "グラフの種類", "pie");
  expect(field(root, "軸を出す")).toBeNull();
});

it("offers the separators by name when a label has two parts, and takes others", async () => {
  const { root, chart } = await chartEditor(bars(["甲"], { dataLabels: { value: true, category: false, percent: false } }));
  labelsField(root).click();
  expect(field(root, "ラベルの区切り")).toBeNull();
  await change(root, "ラベルに項目名を出す", true);
  expect(field(root, "ラベルの区切り").value).toBe(",");
  for (const [typed, separator] of [
    ["/", " / "],
    ["空白", " "],
    ["・", "・"],
    [",", undefined],
  ] as const) {
    await change(root, "ラベルの区切り", typed);
    expect(chart().dataLabels!.separator).toBe(separator);
    expect(field(root, "ラベルの区切り").value).toBe(typed);
  }
});

it("offers the settings that the kind of the chart has", async () => {
  const labels = { value: true, category: false, percent: false };
  const { root } = await chartEditor(bars(["甲"], { grouping: "stacked", dataLabels: labels }));
  labelsField(root).click();
  const shown = () => {
    const popover = root.querySelector(".pg-fields-popover")!;
    const names = [...popover.querySelectorAll(".pg-check .pg-field-name")].map((node) => node.textContent);
    const position = popover.querySelector<HTMLSelectElement>('[aria-label="ラベルの位置"]');
    return [names, position && [...position.options].map((option) => option.textContent)];
  };
  const sections = () => [...root.querySelectorAll<HTMLElement>(".pg-inspector [data-section^=chart]")].map((node) => node.dataset.section);
  const all = ["chart", "chart-elements", "chart-series", "chart-axes"];
  const names = ["値", "項目名", "系列名", "凡例の色の印"];
  const points = ["自動", "右", "上", "下", "左", "中央"];
  // A label outside the end of a bar would lie on the bar that is stacked on it.
  expect([shown(), sections()]).toEqual([[names, ["自動", "中央", "内側の端", "内側の根元"]], all]);
  const expected: Partial<Record<Data["kind"], unknown>> = {
    line: [[names, points], all],
    area: [[names, null], all],
    pie: [
      [
        ["値", "項目名", "割合", "系列名", "凡例の色の印"],
        ["自動", "内側の端", "中央", "外側の端"],
      ],
      ["chart", "chart-elements", "chart-points"],
    ],
    radar: [[names, null], all],
    scatter: [[["Y の値", "X の値", "系列名", "凡例の色の印"], points], all],
    bubble: [[["Y の値", "X の値", "大きさ", "系列名", "凡例の色の印"], points], all],
  };
  for (const [kind, settings] of Object.entries(expected)) {
    await change(root, "グラフの種類", kind);
    expect([shown(), sections()], kind).toEqual(settings);
  }
});

it("changes the labels of all series when each has its own, and says where they differ", async () => {
  const own = { value: true, category: false, percent: false };
  const data = bars(["甲", "乙"]);
  data.series[0]!.dataLabels = own;
  data.series[1]!.dataLabels = { ...own, seriesName: true };
  const { root, chart } = await chartEditor(data);
  expect(labelsField(root).textContent).toBe("混在");
  labelsField(root).click();
  expect([field(root, "ラベルに値を出す"), field(root, "ラベルに系列名を出す")].map((node) => node.indeterminate)).toEqual([false, true]);
  await change(root, "ラベルに項目名を出す", true);
  expect(chart().series.map(({ dataLabels }) => dataLabels)).toEqual([
    { ...own, category: true },
    { ...own, category: true, seriesName: true },
  ]);
  expect(chart()).not.toHaveProperty("dataLabels");
});

it("sets the direction, the stacking, the kinds of the series and the second axis, and has them again after another kind", async () => {
  const deck = createEmptyDeck();
  const color = { kind: "theme" as const, value: "accent1" as const };
  deck.slides.push(
    createSlide("s", [
      createChart("c", createFrame(0, 0, 4000000, 3000000), {
        kind: "bar",
        title: "",
        categories: ["A", "B"],
        series: [
          { name: "a", values: [1, 2], color },
          { name: "b", values: [3, 4], color },
        ],
      }),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  ui = new StandardEditor(root, {
    deck,
    sdk: createEditorSdk(officeEditorExtension),
  });
  ui.canvas.select(["c"]);
  await frame();
  const chart = () => (ui.canvas.editor.deck.slides[0]!.elements[0] as ChartElement).data;
  await change(root, "棒の向き", "horizontal");
  await change(root, "重ね方", "percentStacked");
  expect(chart()).toMatchObject({ direction: "horizontal", grouping: "percentStacked" });
  await change(root, "bの種類", "line");
  await change(root, "bを第2軸で見る", true);
  // Bars beside a line stand upright.
  expect(chart()).toMatchObject({ grouping: "percentStacked", series: [{ name: "a" }, { name: "b", kind: "line", secondaryAxis: true }] });
  expect([drawnChart(chart()).direction, field(root, "棒の向き")]).toEqual([undefined, null]);
  const combined = chart();
  await change(root, "グラフの種類", "radar");
  await change(root, "グラフの種類", "bar");
  expect(chart()).toEqual(combined);
  await change(root, "グラフの種類", "radar");
  await change(root, "レーダーの形", "filled");
  expect(chart().radarStyle).toBe("filled");
  while (ui.canvas.editor.canUndo) ui.canvas.undo();
  expect(chart()).toEqual((deck.slides[0]!.elements[0] as ChartElement).data);
});

it("shows one axis at a time, and keeps the focus on its field that changed", async () => {
  const data = bars(["a", "b"]);
  data.series[1] = { ...data.series[1]!, kind: "line", secondaryAxis: true };
  const { root, chart } = await chartEditor(data);
  const section = () => root.querySelector<HTMLElement>('.pg-inspector [data-section="chart-axes"]')!;
  const names = () => [...section().querySelectorAll(".pg-section-body .pg-field-name")].map((node) => node.textContent);
  const axis = async (name: string) => {
    [...section().querySelectorAll<HTMLElement>('[role="radio"]')].find((node) => node.textContent === name)!.click();
    await frame();
  };
  const all = ["題", "軸を出す", "目盛り線", "範囲", "小", "大", "間隔", "表示形式"];
  expect(names()).toEqual(all);
  const visible = field(root, "縦の軸を出す");
  visible.focus();
  await change(root, "縦の軸を出す", false);
  expect(chart().valueAxis).toEqual({ hidden: true });
  expect(document.activeElement).toBe(field(root, "縦の軸を出す"));
  await axis("横の軸");
  expect(names()).toEqual(["題", "軸を出す", "目盛り線"]);
  await axis("第2軸");
  // The second axis has no lines across the chart.
  expect(names()).toEqual(all.filter((name) => name !== "目盛り線"));
  await change(root, "第2軸の最大", "50");
  expect(chart().secondaryValueAxis).toEqual({ max: 50 });
  expect(names()).toHaveLength(all.length - 1);
});

it("shows the colors of the series beside the closed title of their section, and changes them in it", async () => {
  const data = bars(["売上", "利益"]);
  data.series[1]!.color = { kind: "rgb", value: "00AA00" };
  const { root, chart } = await chartEditor(data);
  const title = root.querySelector<HTMLElement>('.pg-inspector [data-section="chart-series"] h3')!;
  const colors = [...title.querySelectorAll<HTMLElement>(".pg-color-sample")].map((node) => node.style.background);
  expect(colors).toEqual([expect.stringMatching(/^(#|rgb)/), expect.stringMatching(/^(#00AA00|rgb\(0, 170, 0\))$/i)]);
  expect(title.textContent).toBe("系列2系列");
  const swatches = openPopover(field(root, "利益の色")).querySelectorAll<HTMLElement>('[aria-label="テーマの色"] [role="radio"]');
  swatches[4]!.click();
  await frame();
  expect(chart().series.map(({ color }) => color)).toEqual([color, { kind: "theme", value: "accent1" }]);
});

it("removes the limit of an axis from the document when its field is empty", async () => {
  const { root, chart } = await chartEditor(bars(["a"], { valueAxis: { min: 0, max: 10, majorUnit: 5, gridlines: false } }));
  expect(field(root, "縦の軸の最大").value).toBe("10");
  await change(root, "縦の軸の最大", "");
  await change(root, "縦の軸の間隔", "");
  expect(chart().valueAxis).toEqual({ min: 0, gridlines: false });
  expect(field(root, "縦の軸の最大").placeholder).toBe("自動");
  await change(root, "縦の軸の目盛り線", true);
  await change(root, "縦の軸の最小", "");
  expect(chart()).not.toHaveProperty("valueAxis");
});

it("names the axes by where they are, so that lying bars have their values on the horizontal one", async () => {
  const { root, chart } = await chartEditor(bars(["a"], { direction: "horizontal" }));
  await change(root, "横の軸の最大", "20");
  expect(chart().valueAxis).toEqual({ max: 20 });
});

it("changes only the settings that the person touched when an agent changed the chart since the panel was drawn", async () => {
  const labels = { value: true, category: false, percent: false };
  const red = { kind: "rgb", value: "FF0000" } as const;
  const data = bars(["a", "b"], { title: "Old", dataLabels: labels });
  data.series[0]!.dataLabels = labels;
  const { root, chart } = await chartEditor(data);
  /** The agent writes data while the person has typed into the field and not applied it. */
  const apply = async (label: string, value: string | boolean, data: ChartElement["data"]) => {
    const node = field(root, label);
    node.focus();
    node.dispatchEvent(new Event("input", { bubbles: true }));
    const operations = [{ type: "setCustomData" as const, elementId: "c", dataVersion: 3, data }];
    expect(ui.canvas.editor.transact({ operations, origin: "external" })).toMatchObject({ ok: true });
    await change(root, label, value);
  };
  await apply("グラフの題", "Mine", { ...chart(), series: [{ ...chart().series[0]!, values: [9, 9], color: red }, chart().series[1]!] });
  expect(chart()).toMatchObject({ title: "Mine", series: [{ values: [9, 9], color: red }, {}] });
  labelsField(root).click();
  await apply("ラベルに系列名を出す", true, { ...chart(), dataLabels: { value: true, category: true, percent: false } });
  expect(chart().dataLabels).toMatchObject({ category: true, seriesName: true });
  labelsField(root, "aのラベル").click();
  await apply("aのラベルに系列名を出す", true, {
    ...chart(),
    series: [{ ...chart().series[0]!, dataLabels: { value: true, category: true, percent: false } }, chart().series[1]!],
  });
  expect(chart().series[0]!.dataLabels).toMatchObject({ category: true, seriesName: true });
  // The style numbers of PowerPoint have no field, since nothing on the screen shows them, and stay in the document.
  await apply("凡例", "none", { ...chart(), style: { legacy: 7 } });
  expect(chart().style).toEqual({ legacy: 7 });
});
