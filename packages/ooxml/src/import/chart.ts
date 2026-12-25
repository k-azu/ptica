import { type Color, sameJson } from "@ptica/core/app-api";
import { AXIS_CHART_KINDS, ChartData, chartAutoColor, chartLabelPositions, chartSeriesKind } from "@ptica/drawingml/chart";
import { CHART_LABEL_POSITION, isOneOf, LEGEND_POSITION, literals } from "../enums.ts";
import { CHART_MODERN_NS, styleNumber } from "./chart-style.ts";
import type { ImportCode } from "./diagnostics.ts";
import { integerOf, nodes, textOf } from "./helpers.ts";
import { DEFAULT_IMPORT_LABELS } from "./labels.ts";
import { NS, type XmlNode } from "./xml.ts";

export const CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const CHART_URI = CHART_NS;
export const CHART_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

const c = (node: XmlNode | undefined, name: string) =>
  node?.children.find((n): n is XmlNode => typeof n !== "string" && n.namespace === CHART_NS && n.name === name);
const cs = (node: XmlNode | undefined, name: string) => nodes(node).filter((n) => n.namespace === CHART_NS && n.name === name);
const val = (node: XmlNode | undefined) => node?.attributes.val;

/** Coreの種類と、近似して表す OOXML の種類。株価・等高線などは対応しない。 */
const KINDS: Record<string, { kind: ChartData["kind"]; approximated?: string }> = {
  barChart: { kind: "bar" },
  bar3DChart: { kind: "bar", approximated: "Showing the 3-D bar chart in 2-D." },
  lineChart: { kind: "line" },
  line3DChart: { kind: "line", approximated: "Showing the 3-D line chart in 2-D." },
  pieChart: { kind: "pie" },
  pie3DChart: { kind: "pie", approximated: "Showing the 3-D pie chart in 2-D." },
  ofPieChart: { kind: "pie", approximated: "Approximating the pie-of-pie or bar-of-pie chart as a pie chart." },
  doughnutChart: { kind: "doughnut" },
  areaChart: { kind: "area" },
  area3DChart: { kind: "area", approximated: "Showing the 3-D area chart in 2-D." },
  radarChart: { kind: "radar" },
  scatterChart: { kind: "scatter" },
  bubbleChart: { kind: "bubble" },
};
const SERIES_KINDS = literals(ChartData.properties.series.items.properties.kind);
const UNSUPPORTED_GROUPS = new Set(["stockChart", "surfaceChart", "surface3DChart"]);
const LIMITS = { categories: 100, series: 10, label: 256, value: 1e12 };

/** キャッシュの点を位置の順に並べる。抜けた位置は undefined。 */
function points(source: XmlNode | undefined): { values: (string | undefined)[]; count: number } | undefined {
  const cache = [
    c(c(source, "strRef"), "strCache"),
    c(c(source, "numRef"), "numCache"),
    c(source, "strLit"),
    c(source, "numLit"),
    // 複数段の分類は、軸に最も近い段（最初の lvl）を使う。
    cs(c(c(source, "multiLvlStrRef"), "multiLvlStrCache"), "lvl").at(0),
  ].find(Boolean);
  if (!cache) return undefined;
  const declared = val(c(cache, "ptCount"));
  const count = declared === undefined ? cs(cache, "pt").length : integerOf(declared);
  if (count === undefined || count < 0) return undefined;
  const values: (string | undefined)[] = new Array(Math.min(count, 10000)).fill(undefined);
  for (const pt of cs(cache, "pt")) {
    const index = integerOf(pt.attributes.idx);
    if (index !== undefined && index >= 0 && index < values.length) values[index] = textOf(c(pt, "v"));
  }
  return { values, count };
}

// Core chart labels exclude control characters and XML 1.0 non-characters; slice by code points so surrogate pairs are never split.
const label = (text: string) =>
  [...text]
    .filter((char) => {
      const cp = char.codePointAt(0) ?? 0;
      return cp >= 32 && cp !== 0xfffe && cp !== 0xffff;
    })
    .slice(0, LIMITS.label)
    .join("");

const xmlSeparator = (text: string) =>
  [...text]
    .filter((char) => {
      const cp = char.codePointAt(0) ?? 0;
      return (cp >= 32 || cp === 9 || cp === 10 || cp === 13) && cp !== 0xfffe && cp !== 0xffff;
    })
    .slice(0, LIMITS.label)
    .join("");

const numberOf = (text: string | undefined) => {
  const value = Number(text);
  return text === undefined || text === "" || !Number.isFinite(value) ? undefined : value;
};
const clampValue = (value: number) => Math.max(-LIMITS.value, Math.min(LIMITS.value, value));
const drawing = (node: XmlNode | undefined, name: string) => nodes(node).find((n) => n.namespace === NS.drawing && n.name === name);

// c:CT_Booleanは、要素がありvalを省略したときtrue。要素自体の省略とは区別する。
const flag = (node: XmlNode | undefined) => !!node && (val(node) === undefined || val(node) === "1" || val(node) === "true");
const CHART_FORMAT = /^(General|[¥$]?(#,##0|0)(\.0{1,6})?%?)$/;

function formatOf(node: XmlNode | undefined, warn: (code: ImportCode, message: string) => void): string | undefined {
  const format = c(node, "numFmt");
  const code = format?.attributes.formatCode;
  if (!code || flag({ ...format!, attributes: { val: format!.attributes.sourceLinked ?? "0" } }) || code === "General") return undefined;
  if (CHART_FORMAT.test(code)) return code;
  warn("unsupported-chart-format", "Showing an unsupported number format in the general format.");
  return undefined;
}

/** グラフ全体→系列の順に指定を解決する。明示した非表示も保持する。 */
function readDataLabels(
  result: ChartData,
  sources: XmlNode[],
  warn: (code: ImportCode, message: string) => void,
): ChartData["dataLabels"] | undefined {
  const property = (name: string) => sources.map((source) => c(source, name)).findLast(Boolean);
  if (flag(property("delete"))) return undefined;
  const circular = result.kind === "pie" || result.kind === "doughnut";
  const labels: NonNullable<ChartData["dataLabels"]> = {
    value: flag(property("showVal")),
    category: flag(property("showCatName")),
    percent: circular && flag(property("showPercent")),
  };
  if (flag(property("showSerName"))) labels.seriesName = true;
  if (flag(property("showLegendKey"))) labels.legendKey = true;
  if (result.kind === "bubble" && flag(property("showBubbleSize"))) labels.bubbleSize = true;
  const separator = property("separator");
  if (separator) {
    const sepText = xmlSeparator(textOf(separator));
    if (sepText !== ", ") labels.separator = sepText;
  }
  if (!labels.value && !labels.category && !labels.percent && !labels.seriesName && !labels.legendKey && !labels.bubbleSize)
    return undefined;
  const position = CHART_LABEL_POSITION.value(val(property("dLblPos")));
  const usable = result.series.map((s) => chartLabelPositions(result, chartSeriesKind(result, s)));
  if (position && usable.every((list) => list.includes(position)) && !usable.every((list) => list[0] === position))
    labels.position = position;
  const numberFormat = formatOf(
    sources.findLast((source) => !!c(source, "numFmt")),
    warn,
  );
  if (numberFormat && (labels.value || labels.bubbleSize)) labels.numberFormat = numberFormat;
  return labels;
}

function readAxis(
  node: XmlNode | undefined,
  options: { scale: boolean; title: boolean; gridlines: boolean | undefined; percent?: boolean },
  warn: (code: ImportCode, message: string) => void,
): ChartData["valueAxis"] {
  if (!node) return undefined;
  const axis: NonNullable<ChartData["valueAxis"]> = {};
  const title = nodes(c(c(c(node, "title"), "tx"), "rich"))
    .filter((n) => n.namespace === NS.drawing && n.name === "p")
    .map((p) => textOf(p))
    .join(" ")
    .trim();
  if (title && options.title) axis.title = label(title);
  if (flag(c(node, "delete"))) axis.hidden = true;
  const grid = !!c(node, "majorGridlines");
  if (options.gridlines !== undefined && grid !== options.gridlines) axis.gridlines = grid;
  if (options.scale) {
    const scaling = c(node, "scaling");
    const min = numberOf(val(c(scaling, "min"))),
      max = numberOf(val(c(scaling, "max"))),
      unit = numberOf(val(c(node, "majorUnit")));
    if (min !== undefined && (max === undefined || min < max)) axis.min = clampValue(min);
    if (max !== undefined && (min === undefined || min < max)) axis.max = clampValue(max);
    if (unit !== undefined && unit > 0 && unit <= LIMITS.value) axis.majorUnit = unit;
    const format = formatOf(node, warn);
    if (format && !(options.percent && format === "0%")) axis.numberFormat = format;
  }
  return Object.keys(axis).length ? axis : undefined;
}

/** The fill that gives a series or one of its points its color. A lined one shows the color of its line. */
function colorSource(node: XmlNode, lined: boolean): XmlNode | undefined {
  const spPr = c(node, "spPr");
  const fill = drawing(spPr, "solidFill");
  const line = drawing(drawing(spPr, "ln"), "solidFill");
  return lined ? (line ?? drawing(c(c(node, "marker"), "spPr"), "solidFill") ?? fill) : (fill ?? line);
}

/** The colors of the slices of a pie or doughnut chart, or undefined when all are the automatic ones. */
function readPointColors(
  ser: XmlNode,
  categories: readonly string[],
  styles: { color(parent: XmlNode): Color },
  varyColors: XmlNode | undefined,
  seriesColor: Color,
  warn: (code: ImportCode, message: string) => void,
): Color[] | undefined {
  const points = new Map(cs(ser, "dPt").map((point) => [integerOf(val(c(point, "idx"))), c(point, "spPr")]));
  const varied = !varyColors || flag(varyColors);
  const automatic = categories.map((_, i) => chartAutoColor(i));
  let unsupported = false;
  const colors = automatic.map((auto, i) => {
    const spPr = points.get(i);
    const fill = drawing(spPr, "solidFill");
    if (fill) return styles.color(fill);
    if (nodes(spPr).some((n) => n.namespace === NS.drawing && n.name !== "solidFill" && n.name.endsWith("Fill"))) unsupported = true;
    return varied ? auto : seriesColor;
  });
  if (unsupported) warn("unsupported-chart-point", "Showing slices with a gradient, a pattern, a picture or no fill in a single color.");
  return sameJson(colors, automatic) ? undefined : colors;
}

/**
 * グラフの部品（c:chartSpace）を、保存されたキャッシュの値から Core のグラフにする。埋め込みのワークブックは開かない。
 * 棒・折れ線・面の組み合わせは系列ごとの種類（複合グラフ）、別の値の軸を使う種類は第2軸にする。
 * Coreで表せない条件は、近似できれば warn で知らせ、表せなければ undefined を返す（呼び出し側が代替の枠にする）。
 */
/** seriesName names a series without a name, from its index counted from 0. */
export function readChart(
  root: XmlNode,
  styles: { color(parent: XmlNode): Color },
  warn: (code: ImportCode, message: string) => void,
  seriesName: (index: number) => string = DEFAULT_IMPORT_LABELS.seriesName,
): ChartData | undefined {
  const chart = c(root, "chart");
  const plot = c(chart, "plotArea");
  const all = nodes(plot).filter((n) => n.namespace === CHART_NS && (Object.hasOwn(KINDS, n.name) || UNSUPPORTED_GROUPS.has(n.name)));
  const groups = all.filter((n) => Object.hasOwn(KINDS, n.name));
  if (!groups.length) return undefined;
  const base = groups[0]!;
  const kind = KINDS[base.name]!.kind;
  // 棒・折れ線・面は同じ分類の軸に重ねられる。それ以外の種類は1つだけ表す。
  const used = AXIS_CHART_KINDS.has(kind) ? groups.filter((g) => AXIS_CHART_KINDS.has(KINDS[g.name]!.kind)) : [base];
  if (used.length < all.length)
    warn("unsupported-chart-kind", "Omitted chart types that cannot be combined and showing only the supported types.");
  for (const group of used) {
    const approximated = KINDS[group.name]!.approximated;
    if (approximated) warn("unsupported-chart-kind", approximated);
  }

  // 値の軸のID。最初の種類の値の軸を第1軸とし、別の値の軸を使う種類の系列を第2軸にする。
  const valueAxes = new Set(cs(plot, "valAx").map((axis) => val(c(axis, "axId"))));
  const valueAxisOf = (group: XmlNode) =>
    cs(group, "axId")
      .map(val)
      .find((id) => valueAxes.has(id));
  const primaryAxis = valueAxisOf(base);

  const result: ChartData = { kind, title: "", categories: [], series: [] };
  const legacyNode = c(root, "style");
  const modernNode = nodes(root).find((n) => n.namespace === CHART_MODERN_NS && n.name === "style");
  if (legacyNode || modernNode) {
    const legacy = styleNumber(legacyNode, 1, 48),
      modern = styleNumber(modernNode, 101, 148);
    if (legacy !== undefined || modern !== undefined) {
      result.style = { legacy: legacy ?? 2, ...(modern !== undefined ? { modern } : {}) };
      warn("unsupported-chart-style", "Kept the PowerPoint style number. The preview does not reflect the appearance it selects.");
    }
    if ((legacyNode && legacy === undefined) || (modernNode && modern === undefined))
      warn("invalid-chart-style", "Omitted a chart style with out-of-range or unknown settings.");
  }
  const horizontal = (g: XmlNode) => g.name.startsWith("bar") && val(c(g, "barDir")) === "bar";
  if (kind === "bar" && horizontal(base)) {
    if (used.every((g) => KINDS[g.name]!.kind === "bar")) result.direction = "horizontal";
    else warn("unsupported-chart-kind", "Showing a combination of horizontal bars and other types with vertical bars.");
  }
  if (used.some((g) => KINDS[g.name]!.kind === "bar" && horizontal(g) !== horizontal(base)))
    warn("unsupported-chart-kind", "Showing a combination of vertical and horizontal bars in the direction of the first bar series.");
  const groupingOf = (g: XmlNode) => {
    const value = val(c(g, "grouping"));
    return value === "stacked" || value === "percentStacked" ? value : undefined;
  };
  const grouping = AXIS_CHART_KINDS.has(kind) ? groupingOf(base) : undefined;
  if (grouping) result.grouping = grouping;
  if (used.slice(1).some((g) => groupingOf(g) && (KINDS[g.name]!.kind !== kind || groupingOf(g) !== grouping)))
    warn("unsupported-chart-stacking", "Showing stacked second and later types in a combination chart side by side.");

  let elements = used.flatMap((group) => cs(group, "ser").map((ser) => ({ group, ser })));
  if (!elements.length) return undefined;
  if ((kind === "pie" || kind === "doughnut") && elements.length > 1) {
    warn("unsupported-chart-series", "Omitted the second and later series of a pie or doughnut chart.");
    elements = elements.slice(0, 1);
  }
  if (elements.length > LIMITS.series) return undefined;

  const scatter = kind === "scatter" || kind === "bubble";
  const valuesOf = (ser: XmlNode) => points(c(ser, scatter ? "yVal" : "val"));
  const length = Math.max(...elements.map(({ ser }) => valuesOf(ser)?.count ?? 0));
  if (length < 1 || length > LIMITS.categories) return undefined;
  const categorySource = points(c(elements[0]!.ser, scatter ? "xVal" : "cat"));
  result.categories = Array.from({ length }, (_, i) => label(categorySource?.values[i] ?? String(i + 1)));
  let missing = false;
  if (scatter) {
    // 数でないX値（文字の分類）は、Excelと同じく1から順の番号にする。
    const numeric = categorySource?.values.slice(0, length).map(numberOf);
    if (numeric?.every((v) => v !== undefined) && numeric.length === length) result.xValues = numeric.map((v) => clampValue(v!));
  }

  for (const [index, { group, ser }] of elements.entries()) {
    const values = valuesOf(ser);
    if (!values) return undefined;
    const numbers = Array.from({ length }, (_, i) => {
      const value = numberOf(values.values[i]);
      if (value === undefined) {
        missing = true;
        return 0;
      }
      return clampValue(value);
    });
    const tx = c(ser, "tx");
    const name = label(points(tx)?.values[0] ?? textOf(c(tx, "v")) ?? "") || seriesName(index);
    const groupKind = KINDS[group.name]!.kind;
    const lined = groupKind === "line" || groupKind === "scatter" || (groupKind === "radar" && val(c(group, "radarStyle")) !== "filled");
    const source = colorSource(ser, lined);
    // 色の指定がなければ、PowerPointと同じく系列の番号（c:idx）の順にアクセント色を使い、一巡したら明度を変える。
    const idx = integerOf(val(c(ser, "idx")));
    const auto = chartAutoColor(idx !== undefined && idx >= 0 ? idx : index);
    const series: ChartData["series"][number] = { name, values: numbers, color: source ? styles.color(source) : auto };
    if (kind === "pie" || kind === "doughnut") {
      const colors = readPointColors(ser, result.categories, styles, c(base, "varyColors"), series.color, warn);
      if (colors) series.pointColors = colors;
    } else if (
      cs(ser, "dPt").some((point) => {
        const own = colorSource(point, lined);
        return own && !sameJson(styles.color(own), series.color);
      })
    )
      warn("unsupported-chart-point", "Showing points that have a color of their own in the color of their series.");
    if (kind === "bubble") {
      const sizes = points(c(ser, "bubbleSize"));
      series.bubbleSizes = Array.from({ length }, (_, i) => {
        const value = numberOf(sizes?.values[i]);
        if (value === undefined) {
          missing = true;
          return 0;
        }
        return clampValue(value);
      });
      if (flag(c(ser, "bubble3D") ?? c(base, "bubble3D"))) series.bubble3D = true;
      if (c(ser, "invertIfNegative")) series.bubbleInvertIfNegative = flag(c(ser, "invertIfNegative"));
    }
    if (scatter) {
      const sourceX = points(c(ser, "xVal"));
      const xs = Array.from({ length }, (_, i) => clampValue(numberOf(sourceX?.values[i]) ?? i + 1));
      const common = result.xValues ?? result.categories.map((_, i) => i + 1);
      if (xs.some((v, i) => v !== common[i])) series.xValues = xs;
    }
    if (AXIS_CHART_KINDS.has(kind)) {
      if (groupKind !== kind && isOneOf(SERIES_KINDS, groupKind)) series.kind = groupKind;
      if (primaryAxis !== undefined && valueAxisOf(group) !== undefined && valueAxisOf(group) !== primaryAxis) series.secondaryAxis = true;
    }
    result.series.push(series);
  }
  if (missing) warn("unsupported-chart-value", "Showing points without values as 0.");
  if (kind === "pie" || kind === "doughnut") {
    // 円グラフは負の値を絶対値で描く（Excel・PowerPointと同じ）。Coreは非負で合計が正の値だけを表せる。
    const values = result.series[0]!.values;
    if (values.some((v) => v < 0)) {
      warn("unsupported-chart-value", "Showing negative values in a pie or doughnut chart as absolute values.");
      result.series[0]!.values = values.map(Math.abs);
    }
    if (!result.series[0]!.values.some((v) => v > 0)) return undefined;
  }
  if (kind === "doughnut") {
    const hole = numberOf(val(c(base, "holeSize")));
    if (hole !== undefined) result.holeSize = Math.max(10, Math.min(90, Math.round(hole)));
  }
  if (kind === "radar") {
    const style = val(c(base, "radarStyle"));
    // PowerPointは線だけのレーダーも marker と書き、マーカーを symbol="none" で消す。
    const markers = elements.some(({ ser }) => val(c(c(ser, "marker"), "symbol")) !== "none");
    if (style === "filled") result.radarStyle = "filled";
    else if (style === "standard" || !markers) result.radarStyle = "standard";
  }
  if (kind === "bubble") {
    const scale = numberOf(val(c(base, "bubbleScale")));
    if (scale !== undefined && scale !== 100) result.bubbleScale = Math.max(0, Math.min(300, Math.round(scale)));
    const represents = val(c(base, "sizeRepresents"));
    if (represents === "w") result.bubbleSizeRepresents = "w";
    else if (represents && represents !== "area") warn("unsupported-chart-value", "Kept an unknown bubble size representation as area.");
    if (flag(c(base, "showNegBubbles"))) result.showNegativeBubbles = true;
    warn(
      "unsupported-bubble-chart",
      "Kept the bubble data, scale and area or width ratio. Automatic axes, sizes and 3-D effects are approximated on screen.",
    );
  }
  if (kind === "scatter") {
    // PowerPointの「マーカーのみ」は lineMarker と書き、系列の線を noFill にする。
    const style = val(c(base, "scatterStyle")) ?? "marker";
    const lines = style !== "marker" && style !== "none" && elements.some(({ ser }) => !drawing(drawing(c(ser, "spPr"), "ln"), "noFill"));
    if (lines) result.scatterLines = true;
  }
  const titleNode = c(chart, "title");
  const runs = nodes(c(c(titleNode, "tx"), "rich"))
    .filter((n) => n.namespace === NS.drawing && n.name === "p")
    .map((p) => textOf(p));
  const deleted = val(c(chart, "autoTitleDeleted"));
  // 題名の文字がなく自動の題名が有効なとき、PowerPointは系列が1つなら系列名を題名にする。
  const title =
    runs.join(" ").trim() ||
    (titleNode && deleted !== "1" && deleted !== "true" && result.series.length === 1 ? result.series[0]!.name : "");
  result.title = label(title);

  const legend = c(chart, "legend");
  const circular = kind === "pie" || kind === "doughnut";
  const position = legend ? (LEGEND_POSITION.value(val(c(legend, "legendPos")) ?? "r") ?? "right") : "none";
  if (position !== (circular ? "right" : "bottom")) result.legend = position;

  const defaults = elements.map(({ group }, index) =>
    readDataLabels(
      { ...result, series: [result.series[index]!] },
      [c(group, "dLbls")].filter((n): n is XmlNode => !!n),
      warn,
    ),
  );
  if (defaults[0] && defaults.every((labels) => JSON.stringify(labels) === JSON.stringify(defaults[0]))) result.dataLabels = defaults[0];
  for (const [index, { group, ser }] of elements.entries()) {
    const own = c(ser, "dLbls");
    const groupDefault = defaults[index];
    if (own || JSON.stringify(groupDefault) !== JSON.stringify(result.dataLabels)) {
      const labels = readDataLabels(
        { ...result, series: [result.series[index]!] },
        [c(group, "dLbls"), own].filter((n): n is XmlNode => !!n),
        warn,
      );
      result.series[index]!.dataLabels = labels ?? null;
    }
  }

  if (!circular) {
    const baseAxes = cs(base, "axId").map(val);
    const axisById = (id: string | undefined) =>
      nodes(plot).find((n) => n.namespace === CHART_NS && n.name.endsWith("Ax") && val(c(n, "axId")) === id);
    const valueNode = axisById(primaryAxis);
    const otherNode = axisById(baseAxes.find((id) => id !== primaryAxis));
    // 散布図は値の軸が2本で、下または上にあるほうがXの軸。
    const horizontalAxis = (n: XmlNode | undefined) => ["b", "t"].includes(val(c(n, "axPos")) ?? "");
    const [xNode, yNode] = scatter && horizontalAxis(valueNode) ? [valueNode, otherNode] : [otherNode, valueNode];
    const percent = result.grouping === "percentStacked";
    const value = readAxis(yNode, { scale: true, title: kind !== "radar", gridlines: true, percent }, warn);
    if (value) result.valueAxis = value;
    if (kind !== "radar") {
      const category = readAxis(xNode, { scale: scatter, title: true, gridlines: false }, warn);
      if (category) result.categoryAxis = category;
    }
    if (result.series.some((s) => s.secondaryAxis)) {
      const secondary = used.map(valueAxisOf).find((id) => id !== undefined && id !== primaryAxis);
      const axis = readAxis(axisById(secondary), { scale: true, title: true, gridlines: undefined, percent }, warn);
      if (axis) result.secondaryValueAxis = axis;
    }
  }
  return result;
}
