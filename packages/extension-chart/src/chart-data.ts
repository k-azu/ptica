// The data of a chart as the table that a person edits: what each cell holds, and what typing, pasting, removing and swapping
// make of the chart. Every result fits the schema. Row 0 has the names of the series, and the rows after it one category each.
import { CHART_LIMITS, type ChartData, chartAutoColor, isXyChart } from "@ptica/drawingml/chart";

type Series = ChartData["series"][number];

/** What a column holds. A column of X values without a series has those of the chart. */
export interface DataColumn {
  readonly kind: "category" | "x" | "value" | "size";
  readonly series?: number;
}

/** The columns for the kind of the chart. Values that the kind does not draw are in none, and stay as they are. */
export function dataColumns(chart: ChartData): DataColumn[] {
  const xy = isXyChart(chart.kind);
  const ownX = xy && chart.series.some(({ xValues }) => xValues);
  const values = chart.series.flatMap((_, series): DataColumn[] => [
    ...(ownX ? [{ kind: "x", series } as const] : []),
    { kind: "value", series },
    ...(chart.kind === "bubble" ? [{ kind: "size", series } as const] : []),
  ]);
  return ownX ? values : [{ kind: xy ? "x" : "category" }, ...values];
}

export interface DataCell {
  readonly text: string;
  readonly holds: "name" | "number";
  /** The chart uses this value while nobody gave another. */
  readonly automatic?: boolean;
  /** The heading of a column that has no name of its own. */
  readonly fixed?: boolean;
}

const EMPTY_NAME: DataCell = { text: "", holds: "name" };
const EMPTY_NUMBER: DataCell = { text: "", holds: "number" };
const numbered = (length: number) => Array.from({ length }, (_, i) => i + 1);
const xValues = (chart: ChartData, series?: Series): readonly (number | null)[] | undefined => series?.xValues ?? chart.xValues;
const number = (list: readonly (number | null)[] | undefined, index: number, automatic: number): DataCell =>
  list
    ? { text: list[index] === null ? "" : String(list[index]), holds: "number" }
    : { text: String(automatic), holds: "number", automatic: true };

/** What a cell shows. The row and the column after the last ones are empty, and typing there adds one. */
export function dataCell(chart: ChartData, columns: readonly DataColumn[], row: number, column: number): DataCell {
  const { kind, series: index } = columns[column] ?? { kind: "value" };
  const series = index === undefined ? undefined : chart.series[index];
  const i = row - 1;
  if (row === 0) {
    if (kind === "value") return series ? { text: series.name, holds: "name" } : EMPTY_NAME;
    return { text: { category: "", x: "X", size: "大きさ" }[kind], holds: "name", fixed: true };
  }
  if (i >= chart.categories.length) return kind === "category" ? EMPTY_NAME : EMPTY_NUMBER;
  switch (kind) {
    case "category":
      return { text: chart.categories[i]!, holds: "name" };
    case "x":
      return number(xValues(chart, series), i, i + 1);
    case "size":
      return number(series!.bubbleSizes, i, 1);
    case "value":
      return series ? number(series.values, i, 0) : EMPTY_NUMBER;
  }
}

/** Why typed text is no number: it has none, or it is too large for a chart. */
export type Unreadable = "text" | "large";
const NUMBER = /^(?:\d+|\d{1,3}(?:,\d{3})+)?(?:\.\d*)?(?:e[+-]?\d+)?$/iu;
const SIGN = "[-+\\u2212\\u2010-\\u2013\\u25b3\\u25b2]";
const CURRENCY = "[¥$€£₩]";
const WRITTEN = new RegExp(`^(${SIGN})?\\s*${CURRENCY}?\\s*(${SIGN})?\\s*(.*?)\\s*(?:(%)|${CURRENCY}|円)?$`, "u");
/**
 * Reads a number as spreadsheets show it, such as 1,234, 12.5%, ¥500, (300) or △300. Empty text is null, for an empty cell.
 */
export function readNumber(text: string): number | null | Unreadable {
  // Full-width digits and signs become plain ones.
  const plain = text.normalize("NFKC").trim();
  if (!plain) return null;
  const enclosed = /^\((.+)\)$/u.exec(plain);
  const [, before, after, digits = "", percent] = WRITTEN.exec(enclosed?.[1] ?? plain) ?? [];
  if (!NUMBER.test(digits) || !/\d/u.test(digits) || (before && after) || (enclosed && (before || after))) return "text";
  const size = Number(digits.replaceAll(",", ""));
  const negative = enclosed || (before ?? after ?? "+") !== "+";
  // A division by 100 in binary would give 0.07 as 0.07000000000000001.
  const value = (negative ? -1 : 1) * (percent ? Number((size / 100).toPrecision(15)) : size);
  return Math.abs(value) <= 1e12 ? value || 0 : "large";
}
/** Whether the text can be the start of a number, such as - or 1,2, while the person types it. */
export const startsNumber = (text: string): boolean =>
  new RegExp(`^\\(?${SIGN}?\\s*${CURRENCY}?\\s*${SIGN}?\\s*[\\d,]*\\.?\\d*(?:e[+-]?\\d*)?$`, "iu").test(text.normalize("NFKC").trim());

/** A name without the line breaks and other characters that a chart cannot have. */
const readName = (text: string): string =>
  text
    // biome-ignore lint/suspicious/noControlCharactersInRegex: a name of a chart has none of these.
    .replace(/[\u0000-\u001f\ufffe\uffff]+/gu, " ")
    .trim()
    .slice(0, 256)
    // Half of a pair, which UTF-8 cannot encode.
    .replace(/[\ud800-\udfff]/gu, "");

/** Changes every list that has one item for each category in the same way. fill makes an item for a new category. */
function eachList(chart: ChartData, change: <T>(list: readonly T[], fill: (index: number) => T) => T[]): ChartData {
  const empty = () => null;
  const optional = (list: readonly (number | null)[] | undefined) => list && change<number | null>(list, empty);
  const own = optional(chart.xValues);
  return {
    ...chart,
    categories: change<string>(chart.categories, () => ""),
    ...(own && { xValues: own }),
    series: chart.series.map((series) => {
      const x = optional(series.xValues),
        sizes = optional(series.bubbleSizes);
      return {
        ...series,
        values: change<number | null>(series.values, empty),
        ...(x && { xValues: x }),
        ...(sizes && { bubbleSizes: sizes }),
        ...(series.pointColors && { pointColors: change(series.pointColors, chartAutoColor) }),
      };
    }),
  };
}

/** The chart with this many categories, the last ones taken away or added without values. */
const withCategories = (chart: ChartData, count: number): ChartData =>
  count === chart.categories.length
    ? chart
    : eachList(chart, (list, fill) => Array.from({ length: count }, (_, i) => (i < list.length ? list[i]! : fill(i))));

/** The first automatic color that no series has yet. */
function freeColor(series: readonly Series[]): Series["color"] {
  const used = new Set(series.map(({ color }) => JSON.stringify(color)));
  const index = numbered(series.length + 1).findIndex((i) => !used.has(JSON.stringify(chartAutoColor(i - 1))));
  return chartAutoColor(Math.max(0, index));
}
const newSeries = (chart: ChartData, name: string): Series => ({
  name,
  values: chart.categories.map(() => null),
  color: freeColor(chart.series),
});
const defaultName = (index: number) => `系列 ${index + 1}`;
/** The chart with this many series, the last ones taken away or added without values. */
function withSeries(chart: ChartData, count: number): ChartData {
  const series = chart.series.slice(0, count);
  while (series.length < count) series.push(newSeries({ ...chart, series }, defaultName(series.length)));
  return { ...chart, series };
}

/** Whether a row or a column after the last one can be typed into. */
export const canAddRow = (chart: ChartData): boolean => chart.categories.length < CHART_LIMITS.categories;
export const canAddColumn = (chart: ChartData): boolean => chart.series.length < CHART_LIMITS.series;

/** The chart with the content of one cell, which adds the category or the series that the cell is of. */
function withCell(chart: ChartData, { kind, series }: DataColumn, row: number, value: string | number | null): ChartData {
  const i = row - 1;
  const put = <T>(list: readonly T[], item: T) => list.map((own, index) => (index === i ? item : own));
  const change = (edit: (own: Series) => Series) => ({
    ...chart,
    series: chart.series.map((own, index) => (index === series ? edit(own) : own)),
  });
  if (row === 0) return change((own) => ({ ...own, name: String(value ?? "") }));
  if (kind === "category") return { ...chart, categories: put(chart.categories, String(value ?? "")) };
  const cell = value as number | null;
  const automatic = numbered(chart.categories.length);
  if (kind === "x")
    return series === undefined
      ? { ...chart, xValues: put(chart.xValues ?? automatic, cell) }
      : change((own) => ({ ...own, xValues: put(xValues(chart, own) ?? automatic, cell) }));
  if (kind === "size") return change((own) => ({ ...own, bubbleSizes: put(own.bubbleSizes ?? automatic.map(() => 1), cell) }));
  return change((own) => ({ ...own, values: put(own.values, cell) }));
}

/** The chart after typing into a cell, or why the text is no number. */
export function typeCell(chart: ChartData, row: number, column: number, text: string): ChartData | Unreadable {
  const columns = dataColumns(chart);
  const { holds } = dataCell(chart, columns, row, column);
  const value = holds === "name" ? readName(text) : readNumber(text);
  if (value === "text" || value === "large") return holds === "name" ? chart : value;
  // Nothing typed at the edges adds nothing.
  if (!value && value !== 0 && (row > chart.categories.length || !columns[column])) return chart;
  return putCell(chart, row, column, value);
}
function putCell(chart: ChartData, row: number, column: number, value: string | number | null): ChartData {
  const own = dataColumns(chart)[column];
  let next = withCategories(chart, Math.max(chart.categories.length, row));
  if (!own) next = withSeries(next, next.series.length + 1);
  return withCell(next, own ?? { kind: "value", series: next.series.length - 1 }, row, value);
}

export interface DataRange {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** The chart with these cells empty. */
export function clearCells(chart: ChartData, { top, left, bottom, right }: DataRange): ChartData {
  const columns = dataColumns(chart);
  let next = chart;
  for (let row = top; row <= Math.min(bottom, chart.categories.length); row++)
    for (let column = left; column <= Math.min(right, columns.length - 1); column++)
      if (!dataCell(chart, columns, row, column).fixed) next = withCell(next, columns[column]!, row, null);
  return next;
}

/** The chart with empty categories before the one of this row. */
export const insertRows = (chart: ChartData, row: number, count = 1): ChartData =>
  eachList(chart, (list, fill) => list.toSpliced(row - 1, 0, ...Array.from({ length: count }, (_, i) => fill(row - 1 + i))));
/** The chart without the categories of these rows, or undefined when none would be left. */
export function removeRows(chart: ChartData, { top, bottom }: DataRange): ChartData | undefined {
  const first = Math.max(top, 1) - 1;
  const kept = eachList(chart, (list) => list.toSpliced(first, bottom - first));
  return kept.categories.length && kept.categories.length < chart.categories.length ? kept : undefined;
}
/** The series of a column, or the first one for the column before the series. */
export const seriesAt = (chart: ChartData, column: number): number => {
  const own = dataColumns(chart)[column];
  return own ? (own.series ?? 0) : chart.series.length;
};
/** The chart with empty series at this place. */
export function insertSeries(chart: ChartData, index: number, count = 1): ChartData {
  let { series } = chart;
  for (let i = 0; i < count; i++) series = series.toSpliced(index + i, 0, newSeries({ ...chart, series }, ""));
  return { ...chart, series };
}
/** The chart without the series of these columns, or undefined when none would be left. */
export function removeSeries(chart: ChartData, { left, right }: DataRange): ChartData | undefined {
  const gone = new Set(
    dataColumns(chart).flatMap(({ series }, column) => (column >= left && column <= right && series !== undefined ? [series] : [])),
  );
  const series = chart.series.filter((_, index) => !gone.has(index));
  return gone.size && series.length ? { ...chart, series } : undefined;
}

/** Why the categories and the series cannot swap, or undefined when they can. */
export function swapRefusal(chart: ChartData): "kind" | "count" | undefined {
  if (isXyChart(chart.kind)) return "kind";
  return chart.categories.length > CHART_LIMITS.series ? "count" : undefined;
}
/** The chart with its categories as series and its series as categories. Each place keeps its color and its settings. */
export function swapRowsAndColumns(chart: ChartData): ChartData {
  const { xValues: _, ...rest } = chart;
  const sizes = chart.series.some(({ bubbleSizes }) => bubbleSizes);
  const { series: places } = withSeries(chart, chart.categories.length);
  return {
    ...rest,
    categories: chart.series.map(({ name }) => name),
    series: places.map(({ xValues: _x, bubbleSizes: _sizes, pointColors, ...own }, i) => ({
      ...own,
      name: chart.categories[i]!,
      values: chart.series.map(({ values }) => values[i]!),
      ...(sizes && { bubbleSizes: chart.series.map(({ bubbleSizes }) => (bubbleSizes ? bubbleSizes[i]! : 1)) }),
      ...(pointColors && { pointColors: chart.series.map((_, index) => pointColors[index] ?? chartAutoColor(index)) }),
    })),
  };
}

/** The rows and the cells of a range that a spreadsheet copied. A cell in quotes can have tabs and line breaks. */
export function readRange(text: string): string[][] {
  const rows: string[][] = [[]];
  const cell = /(?:"((?:[^"]|"")*)"(?=[\t\n]|$)|([^\t\n]*))(\t|\n|$)/gy;
  const source = text.replaceAll("\r\n", "\n");
  while (cell.lastIndex <= source.length) {
    const [match, quoted, plain = "", end] = cell.exec(source)!;
    rows.at(-1)!.push(quoted === undefined ? plain : quoted.replaceAll('""', '"'));
    if (!end) break;
    if (end === "\n") rows.push([]);
    if (!match) break;
  }
  const filled = (row: readonly string[] | undefined) => row?.some((text) => text.trim()) === true;
  while (rows.length > 1 && !filled(rows.at(-1))) rows.pop();
  // Only the first row needs to give the width. Read missing cells as empty within the chart limits.
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
  while (rows[0]!.length < width) rows[0]!.push("");
  return rows;
}
/** The range as a spreadsheet takes it. */
export function writeRange(chart: ChartData, { top, left, bottom, right }: DataRange): string {
  const columns = dataColumns(chart);
  const quote = (text: string) => (text.startsWith('"') ? `"${text.replaceAll('"', '""')}"` : text);
  return Array.from({ length: bottom - top + 1 }, (_, row) =>
    Array.from({ length: right - left + 1 }, (_, column) => quote(dataCell(chart, columns, top + row, left + column).text)).join("\t"),
  ).join("\n");
}

interface PasteResult {
  readonly chart: ChartData;
  /** The cells whose text is no number. They are empty now. */
  readonly unread: readonly { readonly row: number; readonly column: number; readonly text: string }[];
  /** How many rows and columns the chart has no room for. */
  readonly cut: { readonly rows: number; readonly columns: number };
}

const isText = (text: string) => typeof readNumber(text) === "string";
/**
 * The chart with a range from a spreadsheet. A range with names in its first row and its first column is a whole table, and
 * takes the place of the data. Names in the first column alone go to the categories, and any other range goes where the
 * person is, from this cell on.
 */
export function pasteRange(chart: ChartData, range: readonly (readonly string[])[], at: { row: number; column: number }): PasteResult {
  const [first = [""], ...body] = range;
  if (!body.length && first.length === 1) return put(chart, range, at.row, at.column);
  const xy = isXyChart(chart.kind);
  const corner = !first[0]!.trim();
  const words = (row: readonly string[]) => row.some(isText) && row.every((text) => !text.trim() || isText(text));
  const headed = first.slice(1).some((text) => text.trim()) && (corner || words(first));
  const named = first.length > 1 && (corner || xy || body.some(([name = ""]) => isText(name)));
  if (body.length && headed && named) return put(blank(chart, body.length, first), range, 0, 0);
  // Names of series alone, or above numbers.
  if (!body.length && headed) return put(chart, range, 0, corner ? 0 : Math.max(1, at.column));
  if (words(first) && !body.some(words)) return put(chart, range, 0, at.column);
  const names = !xy && range.some(([name = ""]) => isText(name)) && (first.length > 1 || range.every(words));
  return put(chart, range, Math.max(1, at.row), names ? 0 : at.column);
}
/** The chart with empty cells for a table of this size, which it can hold. The settings of each place stay. */
function blank(chart: ChartData, rows: number, header: readonly string[]): ChartData {
  const perSeries = chart.kind === "bubble" ? 2 : 1;
  // A copied XY grid can have an X column before each series instead of one shared column.
  const stride = perSeries + 1;
  const separate =
    isXyChart(chart.kind) &&
    header.length > stride &&
    header.length % stride === 0 &&
    header.every((name, index) => index % stride !== 0 || name === "X");
  const requested = separate ? header.length / stride : Math.ceil((header.length - 1) / perSeries);
  const count = Math.max(1, Math.min(CHART_LIMITS.series, requested));
  const sized = withSeries(withCategories(chart, Math.min(CHART_LIMITS.categories, rows)), count);
  if (!isXyChart(chart.kind)) return sized;
  const { xValues: _, ...rest } = sized;
  return {
    ...rest,
    series: sized.series.map(({ xValues: _x, ...own }) => (separate ? { ...own, xValues: numbered(sized.categories.length) } : own)),
  };
}
function put(chart: ChartData, range: readonly (readonly string[])[], top: number, left: number): PasteResult {
  const unread: { row: number; column: number; text: string }[] = [];
  const width = range[0]!.length;
  let next = withCategories(chart, Math.max(chart.categories.length, Math.min(CHART_LIMITS.categories, top + range.length - 1)));
  while (dataColumns(next).length < left + width && canAddColumn(next)) next = withSeries(next, next.series.length + 1);
  const columns = dataColumns(next);
  const rows = Math.min(range.length, next.categories.length + 1 - top);
  // One edit of each cell would copy the lists of its series again for each of them.
  const lists = columns.map((_, column) =>
    Array.from({ length: next.categories.length + 1 }, (_, row) => dataCell(next, columns, row, column)),
  );
  const changed = new Set<number>();
  for (let y = 0; y < rows; y++)
    for (let x = 0; x < width && left + x < columns.length; x++) {
      const [row, column, text] = [top + y, left + x, range[y]![x] ?? ""];
      const cell = lists[column]![row]!;
      if (cell.fixed) continue;
      changed.add(column);
      if (cell.holds === "name") {
        lists[column]![row] = { text: readName(text), holds: "name" };
        continue;
      }
      const value = readNumber(text);
      if (typeof value === "string") unread.push({ row, column, text: text.trim() });
      lists[column]![row] = { text: typeof value === "number" ? String(value) : "", holds: "number" };
    }
  for (const column of changed) next = withColumn(next, columns[column]!, lists[column]!);
  return { chart: next, unread, cut: { rows: range.length - rows, columns: Math.max(0, left + width - columns.length) } };
}
function withColumn(chart: ChartData, { kind, series }: DataColumn, [head, ...cells]: readonly DataCell[]): ChartData {
  if (kind === "category") return { ...chart, categories: cells.map(({ text }) => text) };
  const values = cells.map(({ text }) => (text ? Number(text) : null));
  if (kind === "x" && series === undefined) return { ...chart, xValues: values };
  const own = { x: { xValues: values }, size: { bubbleSizes: values }, value: { values, name: head!.text } }[kind];
  return { ...chart, series: chart.series.map((other, index) => (index === series ? { ...other, ...own } : other)) };
}

export type EmptyReason = "values" | "slices" | "sizes" | "points";
/** Why the chart has nothing to draw, or undefined when it has. */
export function emptyReason(chart: ChartData): EmptyReason | undefined {
  const { kind, series } = chart;
  if (kind === "pie" || kind === "doughnut") return series[0]!.values.some((value) => value) ? undefined : "slices";
  if (series.every(({ values }) => values.every((value) => value === null))) return "values";
  if (!isXyChart(kind)) return undefined;
  const points = series.flatMap((own) =>
    own.values.flatMap((value, i) =>
      value === null || xValues(chart, own)?.[i] === null ? [] : [own.bubbleSizes ? own.bubbleSizes[i]! : 1],
    ),
  );
  if (!points.length) return "points";
  return kind === "bubble" && !points.some((size) => (chart.showNegativeBubbles ? size : (size ?? 0) > 0)) ? "sizes" : undefined;
}
