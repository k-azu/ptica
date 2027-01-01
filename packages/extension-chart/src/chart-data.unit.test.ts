import { CHART_LIMITS, ChartData, changeChartKind, chartAutoColor, chartDataErrors } from "@ptica/drawingml/chart";
import Value from "typebox/value";
import { expect, it } from "vitest";
import {
  clearCells,
  dataCell,
  dataColumns,
  emptyReason,
  insertRows,
  insertSeries,
  pasteRange,
  readNumber,
  readRange,
  removeRows,
  removeSeries,
  swapRefusal,
  swapRowsAndColumns,
  typeCell,
  writeRange,
} from "./chart-data.ts";

const chart = (kind: ChartData["kind"] = "bar", rest: Partial<ChartData> = {}): ChartData => ({
  kind,
  title: "",
  categories: ["1月", "2月"],
  series: [
    { name: "売上", values: [1, 2], color: chartAutoColor(0) },
    { name: "利益", values: [3, null], color: chartAutoColor(1) },
  ],
  ...rest,
});
/** The table with its heading, as a person reads it. */
const table = (data: ChartData) => {
  const columns = dataColumns(data);
  return Array.from({ length: data.categories.length + 1 }, (_, row) =>
    columns.map((_, column) => dataCell(data, columns, row, column).text),
  );
};
const typed = (data: ChartData, row: number, column: number, text: string): ChartData => {
  const next = typeCell(data, row, column, text);
  if (typeof next === "string") throw new Error(`${text} is no number: ${next}`);
  return next;
};
const paste = (data: ChartData, text: string, row = 1, column = 1) => pasteRange(data, readRange(text), { row, column });

it.each([
  ["1,234,567.8", 1234567.8],
  ["12.5%", 0.125],
  ["7%", 0.07],
  ["¥1,200", 1200],
  ["￥１，２００", 1200],
  ["-¥5", -5],
  ["¥-5", -5],
  ["$1.50", 1.5],
  ["3 €", 3],
  ["1,500円", 1500],
  ["(300)", -300],
  ["△300", -300],
  ["▲1,000", -1000],
  ["−4", -4],
  ["+8%", 0.08],
  ["1.5E+3", 1500],
  [" 6 ", 6],
  [".5", 0.5],
  ["-0", 0],
  ["", null],
  ["  ", null],
  ["1,2", "text"],
  ["1.234.567", "text"],
  ["4.2億円", "text"],
  ["-", "text"],
  ["#N/A", "text"],
  ["(-3)", "text"],
  ["--3", "text"],
  ["NaN", "text"],
  ["2e12", "large"],
])("reads %j as %j", (text, value) => {
  expect(readNumber(text)).toBe(value);
});

it("shows the columns that the kind of the chart draws", () => {
  const sizes = chart("bubble");
  sizes.series[1]!.bubbleSizes = [5, null];
  expect(table(chart())).toEqual([
    ["", "売上", "利益"],
    ["1月", "1", "3"],
    ["2月", "2", ""],
  ]);
  expect(table(sizes)).toEqual([
    ["X", "売上", "大きさ", "利益", "大きさ"],
    ["1", "1", "1", "3", "5"],
    ["2", "2", "1", "", ""],
  ]);
  const own = chart("scatter", { xValues: [10, 20] });
  own.series[1]!.xValues = [7, 8];
  expect(table(own)).toEqual([
    ["X", "売上", "X", "利益"],
    ["10", "1", "7", "3"],
    ["20", "2", "8", ""],
  ]);
});

it("types into a cell, and adds a category or a series at the edges", () => {
  expect(typed(chart(), 1, 1, "1,000").series[0]!.values).toEqual([1000, 2]);
  expect(typed(chart(), 1, 1, " ").series[0]!.values).toEqual([null, 2]);
  expect(typed(chart(), 0, 2, " 粗利\n率 ").series[1]!.name).toBe("粗利 率");
  expect(typeCell(chart(), 1, 1, "abc")).toBe("text");
  expect(typeCell(chart(), 1, 1, "1e13")).toBe("large");
  expect(table(typed(chart(), 3, 0, "3月"))).toEqual([...table(chart()), ["3月", "", ""]]);
  expect(table(typed(chart(), 3, 2, "9"))).toEqual([...table(chart()), ["", "", "9"]]);
  const third = typed(chart(), 2, 3, "9");
  expect(third.series[2]).toEqual({ name: "系列 3", values: [null, 9], color: chartAutoColor(2) });
  expect(typed(chart(), 0, 3, "費用").series[2]!.name).toBe("費用");
  for (const [row, column] of [
    [3, 0],
    [3, 1],
    [1, 3],
    [0, 3],
  ] as const)
    expect(typeCell(chart(), row, column, " ")).toEqual(chart());
  // A new series takes a color that no other has.
  expect(typed({ ...chart(), series: chart().series.slice(1) }, 0, 2, "費用").series[1]!.color).toEqual(chartAutoColor(0));
});

it("types X values and sizes over the automatic ones, and adds a slice with an automatic color", () => {
  expect(typed(chart("scatter"), 2, 0, "5").xValues).toEqual([1, 5]);
  expect(typed(chart("bubble"), 1, 2, "9").series[0]!.bubbleSizes).toEqual([9, 1]);
  expect(typed(chart("bubble"), 1, 5, "9").series[2]).toMatchObject({ name: "系列 3", values: [9, null] });
  const pie = chart("pie");
  pie.series[0]!.pointColors = [chartAutoColor(4), chartAutoColor(5)];
  expect(typed(pie, 3, 0, "3月").series[0]!.pointColors).toEqual([chartAutoColor(4), chartAutoColor(5), chartAutoColor(2)]);
});

it("pastes a table with headings in place of the data, and keeps the colors", () => {
  const { chart: pasted, unread } = paste(
    chart(),
    "\t売上\t前年比\t費用\r\n第1四半期\t¥4,200\t8%\t\r\n第2四半期\t4,600\tn/a\t(5)\r\n第3四半期\t5,100\t12%\t1\r\n",
    2,
    2,
  );
  expect(table(pasted)).toEqual([
    ["", "売上", "前年比", "費用"],
    ["第1四半期", "4200", "0.08", ""],
    ["第2四半期", "4600", "", "-5"],
    ["第3四半期", "5100", "0.12", "1"],
  ]);
  expect(unread).toEqual([{ row: 2, column: 2, text: "n/a" }]);
  expect(pasted.series.map(({ color }) => color)).toEqual([0, 1, 2].map(chartAutoColor));
  // The names of the columns can be years when the corner is empty.
  expect(table(paste(chart(), "\t2024\t2025\n国内\t1\t2").chart)).toEqual([
    ["", "2024", "2025"],
    ["国内", "1", "2"],
  ]);
  expect(table(paste(chart(), "地域\t件数\n国内\t1").chart)).toEqual([
    ["", "件数"],
    ["国内", "1"],
  ]);
});

it("pastes numbers where the person is, and names to the categories", () => {
  expect(table(paste(chart(), "7\t8\n9\t10\n11\t12", 2, 2).chart)).toEqual([
    ["", "売上", "利益", "系列 3"],
    ["1月", "1", "3", ""],
    ["2月", "2", "7", "8"],
    ["", "", "9", "10"],
    ["", "", "11", "12"],
  ]);
  expect(table(paste(chart(), "3月\t5\n4月\t6", 3, 1).chart)).toEqual([...table(chart()), ["3月", "5", ""], ["4月", "6", ""]]);
  expect(table(paste(chart(), "春\n夏", 1, 0).chart).map(([name]) => name)).toEqual(["", "春", "夏"]);
  // Years without a heading are categories where the person is in the first column.
  expect(table(paste(chart(), "2024\t1\n2025\t2", 1, 0).chart).slice(1)).toEqual([
    ["2024", "1", "3"],
    ["2025", "2", ""],
  ]);
  expect(table(paste(chart(), "費用\n1\n2", 1, 2).chart)).toEqual([
    ["", "売上", "費用"],
    ["1月", "1", "1"],
    ["2月", "2", "2"],
  ]);
  expect(table(paste(chart(), "春\n夏", 1, 1).chart).map(([name]) => name)).toEqual(["", "春", "夏"]);
  for (const names of ["売上高\t経費", "\t売上高\t経費"])
    expect(table(paste(chart(), names, 2, 0).chart)[0]).toEqual(["", "売上高", "経費"]);
});

it("pastes points of a scatter and a bubble chart", () => {
  const own = chart("scatter");
  own.series[0]!.xValues = [5, 6];
  const { chart: scatter } = paste(own, "広告費\t売上\n10\t100\n20\t\n30\t300");
  expect([scatter.xValues, scatter.series]).toEqual([[10, 20, 30], [{ name: "売上", values: [100, null, 300], color: chartAutoColor(0) }]]);
  const { chart: bubble } = paste(chart("bubble"), "X\t東\t大きさ\t西\t大きさ\n1\t2\t3\t4\t5");
  expect(bubble.series).toMatchObject([
    { name: "東", values: [2], bubbleSizes: [3] },
    { name: "西", values: [4], bubbleSizes: [5] },
  ]);
});

it.each(["scatter", "bubble"] as const)("keeps separate X columns when pasting a whole %s grid", (kind) => {
  const data = chart(kind);
  data.series[0]!.xValues = [5, 6];
  data.series[1]!.xValues = [7, 8];
  const all = { top: 0, left: 0, bottom: 2, right: dataColumns(data).length - 1 };
  const result = paste(chart(kind), writeRange(data, all));
  // A column that was read as a series would show the same text in the grid.
  expect(result.chart.series.map(({ name, xValues }) => [name, xValues])).toEqual(data.series.map(({ name, xValues }) => [name, xValues]));
  expect(table(result.chart)).toEqual(table(data));
  expect(chartDataErrors(result.chart)).toEqual([]);
});

it("reads cells in quotes, and copies a range that it reads again", () => {
  expect(readRange('"a\nb"\t"c ""d"""\n1\t\n\n')).toEqual([
    ["a\nb", 'c "d"'],
    ["1", ""],
  ]);
  expect(readRange('5" pipe\t2')).toEqual([['5" pipe', "2"]]);
  const data = typed(chart(), 0, 1, '"売"上');
  const all = { top: 0, left: 0, bottom: 2, right: 2 };
  expect(writeRange(data, all)).toBe('\t"""売""上"\t利益\n1月\t1\t3\n2月\t2\t');
  expect(paste(chart("bar", { categories: ["x"], series: [{ ...data.series[0]!, values: [0] }] }), writeRange(data, all)).chart).toEqual(
    data,
  );
});

it("reports excess rows even when a spreadsheet has more rows than a function can take as arguments", () => {
  const count = 500000;
  const result = paste(chart(), "1\n".repeat(count));
  expect(result.cut.rows).toBe(count - CHART_LIMITS.categories);
});

it("clears missing cells in a ragged range up to its widest row", () => {
  const result = paste(chart(), "1\n2\t3\t4");
  expect(result.chart.series.map(({ values }) => values)).toEqual([
    [1, 2],
    [null, 3],
    [null, 4],
  ]);
});

it("cuts a range that the chart has no room for, and says how much", () => {
  const rows = Array.from({ length: CHART_LIMITS.categories + 5 }, (_, i) => `${i}\t${i}`);
  const { chart: long, cut } = paste(chart(), `\ta\n${rows.join("\n")}`);
  expect([long.categories.length, cut]).toEqual([CHART_LIMITS.categories, { rows: 5, columns: 0 }]);
  expect(chartDataErrors(long)).toEqual([]);
  const wide = `a${"\t1".repeat(CHART_LIMITS.series + 2)}`;
  expect(paste(chart(), wide)).toMatchObject({ cut: { rows: 0, columns: 2 } });
});

it("clears cells, and adds and removes rows and series", () => {
  expect(table(clearCells(chart(), { top: 0, left: 0, bottom: 1, right: 1 }))).toEqual([
    ["", "", "利益"],
    ["", "", "3"],
    ["2月", "2", ""],
  ]);
  expect(table(insertRows(chart(), 2))).toEqual([
    ["", "売上", "利益"],
    ["1月", "1", "3"],
    ["", "", ""],
    ["2月", "2", ""],
  ]);
  expect(insertRows(chart(), 3, 2).categories).toEqual(["1月", "2月", "", ""]);
  expect(insertSeries(chart(), 1).series.map(({ name }) => name)).toEqual(["売上", "", "利益"]);
  const two = insertSeries(chart(), 0, 2).series;
  expect(two.map(({ name }) => name)).toEqual(["", "", "売上", "利益"]);
  expect(new Set(two.map(({ color }) => JSON.stringify(color))).size).toBe(4);
  expect(removeRows(chart(), { top: 1, left: 0, bottom: 1, right: 0 })!.categories).toEqual(["2月"]);
  expect(removeRows(chart(), { top: 0, left: 0, bottom: 2, right: 0 })).toBeUndefined();
  expect(removeRows(chart(), { top: 3, left: 0, bottom: 3, right: 0 })).toBeUndefined();
  expect(removeSeries(chart(), { top: 1, left: 1, bottom: 1, right: 1 })!.series.map(({ name }) => name)).toEqual(["利益"]);
  expect(removeSeries(chart(), { top: 1, left: 0, bottom: 1, right: 0 })).toBeUndefined();
  expect(removeSeries(chart(), { top: 1, left: 1, bottom: 1, right: 2 })).toBeUndefined();
});

it("swaps the rows and the columns, and swaps them back", () => {
  const data = chart("bar", {
    categories: ["1月", "2月", "3月"],
    series: chart().series.map((own) => ({ ...own, values: [...own.values, 4] })),
  });
  const swapped = swapRowsAndColumns(data);
  expect(table(swapped)).toEqual([
    ["", "1月", "2月", "3月"],
    ["売上", "1", "2", "4"],
    ["利益", "3", "", "4"],
  ]);
  expect(swapRowsAndColumns(swapped)).toEqual(data);
  expect(swapRefusal(data)).toBeUndefined();
  expect(swapRefusal(chart("bubble"))).toBe("kind");
  const long = numberedCategories(CHART_LIMITS.series + 1);
  expect(swapRefusal(chart("bar", { categories: long }))).toBe("count");
});
const numberedCategories = (length: number) => Array.from({ length }, (_, i) => String(i + 1));

it("tells why a chart has nothing to draw", () => {
  const values = (kind: ChartData["kind"], values: (number | null)[], rest: Partial<ChartData["series"][number]> = {}) =>
    emptyReason(chart(kind, { series: [{ name: "x", values, color: chartAutoColor(0), ...rest }] }));
  expect([values("bar", [null, null]), values("bar", [0, null])]).toEqual(["values", undefined]);
  expect([values("pie", [0, null]), values("pie", [-1, null])]).toEqual(["slices", undefined]);
  expect([values("scatter", [1, null], { xValues: [null, 2] }), values("scatter", [1, null])]).toEqual(["points", undefined]);
  expect([values("bubble", [1, 2], { bubbleSizes: [0, null] }), values("bubble", [1, 2])]).toEqual(["sizes", undefined]);
});

// Validates the whole chart after each of 3,000 random edits. It takes about 2 s alone and can pass 5 s in a run of all unit tests.
it("keeps the chart valid through any order of edits", { timeout: 20_000 }, () => {
  let seed = 20261225;
  const random = (count: number) => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return Math.floor((seed / 2 ** 32) * count);
  };
  const texts = ["", "5", "-3", "12%", "1,234", "x", "売\t上", "\ud800a", "1e99"];
  const kinds = ["bar", "line", "area", "pie", "doughnut", "radar", "scatter", "bubble"] as const;
  let data = chart();
  for (let i = 0; i < 3000; i++) {
    const row = random(data.categories.length + 2),
      column = random(dataColumns(data).length + 1);
    const range = { top: row, left: column, bottom: row + random(3), right: column + random(3) };
    const text = Array.from({ length: 1 + random(3) }, () =>
      Array.from({ length: 1 + random(4) }, () => texts[random(texts.length)]).join("\t"),
    ).join("\n");
    const edits: (() => ChartData | string | undefined)[] = [
      () => typeCell(data, row, column, texts[random(texts.length)]!),
      () => typeCell(data, row, column, texts[random(texts.length)]!),
      () => clearCells(data, range),
      () => paste(data, text, row, column).chart,
      () => removeRows(data, range),
      () => removeSeries(data, range),
      () => insertRows(data, Math.max(1, row), 1 + random(3)),
      () => insertSeries(data, random(data.series.length + 1), 1 + random(2)),
      () => (swapRefusal(data) ? undefined : swapRowsAndColumns(data)),
      () => changeChartKind(data, kinds[random(kinds.length)]!),
    ];
    const next = edits[random(edits.length)]!();
    if (next && typeof next !== "string") data = next;
    if (data.categories.length > 12) data = removeRows(data, { top: 6, left: 0, bottom: 99, right: 0 })!;
    if (data.series.length > 8) data = { ...data, series: data.series.slice(0, 3) };
    if (!Value.Check(ChartData, data) || chartDataErrors(data).length)
      throw new Error(
        `Invalid after ${i} edits: ${JSON.stringify([...Value.Errors(ChartData, data)].slice(0, 2))} ${chartDataErrors(data)}`,
      );
  }
});
