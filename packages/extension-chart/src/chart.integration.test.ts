import { type ChartData, chartToTsv } from "@ptica/drawingml/chart";
import { addChart, CHART_ID, chartExtension, chartFromTsv, isChartElement } from "@ptica/extension-chart";
import { createEmptyDeck, createFrame, createSlide, Editor, validateDeck } from "@ptica/extension-office/app-api";
import { expect, it } from "vitest";

it("系列別X値と他の編集を混ぜても全操作をUndo/Redoできる", async () => {
  const { moveBy } = await import("@ptica/extension-office/model");
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck, { extensions: chartExtension.model });
  expect(
    editor.transact({
      operations: addChart(deck, "s", "c", createFrame(0, 0, 4000000, 3000000), chartFromTsv("項目\t甲\t乙\n1\t10\t20", "scatter")),
    }).ok,
  ).toBe(true);
  const before = editor.deck;
  let seed = 1234;
  for (let i = 0; i < 30; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const ops =
      i % 3 === 0
        ? moveBy(editor.deck, ["c"], seed % 10000, -100)
        : [
            {
              type: "setCustomData" as const,
              elementId: "c",
              dataVersion: 3,
              data: chartFromTsv(`項目(XY)\t甲 X\t甲 Y\t乙 X\t乙 Y\n1\t1\t10\t${seed % 100}\t20`, "scatter"),
            },
          ];
    expect(editor.transact({ operations: ops }).ok).toBe(true);
  }
  const after = editor.deck;
  for (let i = 0; i < 30; i++) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  for (let i = 0; i < 30; i++) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

it("undoes and redoes the insertion of many charts, and refuses values that do not fit the categories", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck, { extensions: chartExtension.model }),
    before = e.deck;
  for (let i = 0; i < 24; i++) {
    const kind = ["bar", "line", "pie"][i % 3] as "bar" | "line" | "pie";
    const data = chartFromTsv(`項目\t系列\nA\t${i + 1}\nB\t${i + 2}`, kind, "売上");
    expect(chartToTsv(data)).toContain(`A\t${i + 1}`);
    expect(e.transact({ operations: addChart(e.deck, "s", `c${i}`, createFrame(0, 0, 4000000, 3000000), data) }).ok).toBe(true);
  }
  const after = e.deck;
  expect(validateDeck(after)).toEqual([]);
  while (e.canUndo) e.undo();
  expect(e.deck).toEqual(before);
  while (e.canRedo) e.redo();
  expect(e.deck).toEqual(after);
  const wrong = chartFromTsv("項目\t系列\nA\t1\nB\t2", "pie");
  wrong.categories.pop();
  expect(e.transact({ operations: [{ type: "setCustomData", elementId: "c2", dataVersion: 3, data: wrong }] }).ok).toBe(false);
  expect(chartFromTsv("項目\t系列\nA\t", "bar").series[0]!.values).toEqual([null]);
  expect(() => chartFromTsv("項目\t系列\nA\tNaN", "bar")).toThrow(expect.objectContaining({ code: "invalid-chart-data" }));
});

it("画像への接続・経路の変更をUndoで元の省略状態へ戻す", async () => {
  const { createImage, createShape, addConnector, moveBy } = await import("@ptica/extension-office/model");
  const d = createEmptyDeck();
  d.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 1, pixelHeight: 1 });
  d.slides.push(
    createSlide("s", [
      createImage("image", "asset", createFrame(0, 0, 1000000, 1000000)),
      createShape("shape", "rect", createFrame(4000000, 2000000, 1000000, 1000000)),
    ]),
  );
  const e = new Editor(d, { extensions: chartExtension.model });
  expect(e.transact({ operations: addConnector(e.deck, "c", "image", "shape", "elbow") }).ok).toBe(true);
  const before = e.deck;
  expect(e.transact({ operations: moveBy(e.deck, ["image"], 200000, 0) }).ok).toBe(true);
  expect(validateDeck(e.deck)).toEqual([]);
  e.undo();
  expect(e.deck).toEqual(before);
  const shape = e.deck.slides[0]!.elements[1]!;
  expect(e.transact({ operations: [{ type: "setElementProps", elementId: shape.id, props: { routing: "elbow" } }] }).ok).toBe(false);
});

it("旧版を名乗るグラフとXMLで表現できない文字を拒否する", async () => {
  const { migrateDeck } = await import("@ptica/extension-office/model");
  const { createChart } = await import("@ptica/extension-chart");
  const d = createEmptyDeck();
  d.slides.push(createSlide("s", [createChart("chart", createFrame(0, 0, 1000000, 1000000), chartFromTsv("項目\t系列\nA\t1", "bar"))]));
  expect(() => migrateDeck({ ...d, schemaVersion: 1 })).toThrow(expect.objectContaining({ code: "invalid-document" }));
  const chart = d.slides[0]!.elements[0]!;
  if (!isChartElement(chart)) throw new Error("グラフがありません");
  chart.data.title = "\ud800";
  expect(chartExtension.model.diagnostics(d).some((d) => d.code === "extension-data")).toBe(true);
  await expect(Editor.create(d, { extensions: chartExtension.model, yieldControl: async () => {} })).rejects.toThrow(/extension-data/);
});

it("色の指定がない系列は、アクセント色を一巡するごとにOfficeの既定の配色と同じ明度の変換を加える", async () => {
  const { chartAutoColor } = await import("@ptica/drawingml/chart");
  expect(chartAutoColor(0)).toEqual({ kind: "theme", value: "accent1" });
  expect(chartAutoColor(5)).toEqual({ kind: "theme", value: "accent6" });
  expect(chartAutoColor(6)).toEqual({ kind: "theme", value: "accent1", transforms: [{ kind: "lumMod", value: 60000 }] });
  expect(chartAutoColor(13)).toEqual({
    kind: "theme",
    value: "accent2",
    transforms: [
      { kind: "lumMod", value: 80000 },
      { kind: "lumOff", value: 20000 },
    ],
  });
  // 9通りの変換を使い切ると最初へ戻る。
  expect(chartAutoColor(54)).toEqual(chartAutoColor(0));
  const tsv = `${["項目", ...Array.from({ length: 8 }, (_, i) => `系列${i + 1}`)].join("\t")}\nA${"\t1".repeat(8)}`;
  expect(chartFromTsv(tsv, "bar").series[6]!.color).toEqual(chartAutoColor(6));
});

it("checks a new chart for what its kind does not draw, and keeps it in a document", async () => {
  const { chartDataErrors, chartKindErrors } = await import("@ptica/drawingml/chart");
  const { validateDeck: validate } = await import("@ptica/extension-office/model");
  const color = { kind: "theme" as const, value: "accent1" as const };
  const base = { title: "", categories: ["A", "B"], series: [{ name: "x", values: [1, 2], color }] };
  expect(chartDataErrors({ ...base, kind: "bar", direction: "horizontal", grouping: "stacked" })).toEqual([]);
  expect(chartDataErrors({ ...base, kind: "scatter", xValues: [1, 2], scatterLines: true })).toEqual([]);
  expect(chartDataErrors({ ...base, kind: "doughnut", holeSize: 40 })).toEqual([]);
  expect(chartDataErrors({ ...base, kind: "radar", radarStyle: "filled" })).toEqual([]);
  for (const wrong of [
    { ...base, kind: "pie" as const, grouping: "stacked" as const },
    { ...base, kind: "line" as const, direction: "horizontal" as const },
    { ...base, kind: "bar" as const, direction: "horizontal" as const, series: [{ ...base.series[0]!, kind: "line" as const }] },
    { ...base, kind: "radar" as const, series: [{ ...base.series[0]!, secondaryAxis: true }] },
    { ...base, kind: "bar" as const, holeSize: 50 },
    { ...base, kind: "doughnut" as const, series: [...base.series, ...base.series] },
  ]) {
    expect(chartKindErrors(wrong), JSON.stringify(wrong)).toHaveLength(1);
    expect(chartDataErrors(wrong), JSON.stringify(wrong)).toEqual([]);
  }
  expect(chartDataErrors({ ...base, kind: "scatter", xValues: [1] })).toHaveLength(1);
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const e = new Editor(deck, { extensions: chartExtension.model });
  const add = (chart: ChartData) => e.transact({ operations: addChart(e.deck, "s", "c", createFrame(0, 0, 100, 100), chart) }).ok;
  expect(add({ ...base, kind: "scatter", xValues: [1] })).toBe(false);
  expect(add({ ...base, kind: "pie", grouping: "stacked" })).toBe(true);
  expect(validate(e.deck)).toEqual([]);
  const create = (chart: ChartData) => () => e.extensions.createElement(CHART_ID, "new", chart, createFrame(0, 0, 100, 100));
  expect(create({ ...base, kind: "pie", grouping: "stacked" })).toThrow(expect.objectContaining({ code: "invalid-chart-data" }));
  expect(create({ ...base, kind: "pie" })()).toMatchObject({ dataVersion: 3 });
});

it("グラフ拡張の入口は独立したモデルの値と互換で、入力エラーの契約も保持する", async () => {
  const domain = await import("@ptica/drawingml/chart");
  const core = await import("./index.ts");
  const text = "項目\t件数\n甲\t2\n乙\t-4";
  expect(core.ChartData).toBe(domain.ChartData);
  expect(core.chartFromTsv(text, "bar")).toEqual(domain.chartFromTsv(text, "bar"));
  expect(() => core.chartFromTsv("列不足", "bar")).toThrowError(
    expect.objectContaining({ name: "OperationError", code: "invalid-chart-data" }),
  );
});
