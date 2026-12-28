import { EMU_PER_POINT, OperationError, resolveColor, type Theme } from "@ptica/core/app-api";
import {
  CHART_STYLE,
  type ChartData,
  chartLabelInside,
  chartLabelPosition,
  chartLabelText,
  chartPointColor,
  chartSeriesKind,
  chartSeriesLabels,
  drawnChart,
  formatChartNumber,
  isCircularChart,
} from "@ptica/drawingml/chart";
import { type CustomRenderer, CustomRendererRegistry, type CustomRenderInstance } from "@ptica/renderer";
import { cssColor, cssFontFamily } from "@ptica/renderer/adapter";
import type { RenderExtension } from "@ptica/sdk/render";
import { bubbleTexture } from "./bubble-shading.ts";
import { chartExtension } from "./index.ts";
import { CHART_DATA_VERSION, CHART_ID, type ChartElement, isChartElement } from "./model.ts";

/**
 * グラフの割り付けの値（pt。グラフの枠の上端・左端から）。座標はグラフの枠と同じ大きさのptで、文字はptで固定し、
 * 題名・凡例・軸の文字を除いた残りを描画領域にする。余白や文字の位置は
 * tests/visual/charts-deck.tsのPowerPoint参照PDFに基づく。
 */
export const LAYOUT = {
  /** 枠の内側の余白。題名なしの描画領域の上端・右端、円の下端。 */
  padding: 10.8,
  /** 目盛りの数字の左端。 */
  tickLabelLeft: 6.6,
  /** 目盛りの数字の右端から描画領域の左端まで。 */
  tickGap: 11,
  /** 目盛りの数字のベースラインの、目盛り線からの下がり（軸の文字の大きさに対する倍率）。 */
  tickBaseline: 0.41,
  /** 題名のベースライン（18.62ptの題名で29.5pt）。 */
  titleBaseline: 29.5,
  /** 題名のベースラインから描画領域の上端まで。 */
  titlePlotGap: 21.5,
  /** 凡例のベースラインの、枠の下端からの位置（下の凡例）。 */
  legendBaseline: 12.4,
  /** 凡例の見本の一辺、見本と文字の間、項目どうしの間。見本の中心はベースラインの上（文字の大きさに対する倍率）。 */
  legendSwatch: 6.4,
  legendGap: 3.2,
  legendItemGap: 7.4,
  legendSwatchCenter: 0.36,
  /** 折れ線の凡例の見本（線とその中央のマーカー）の幅。 */
  legendLine: 21.75,
  /**
   * 分類の文字のベースラインの、分類の軸の線からの下がりと、その下の凡例のベースラインまで。
   * 和文を含む分類は行が高い。値に負があると軸の線は描画領域の中にあり、文字は線のすぐ下に重ねて帯を取らない。
   */
  categoryBaseline: { eastAsian: 23.2, latin: 20.4 },
  categoryToLegend: { eastAsian: 26.1, latin: 23.5 },
  /** 分類の帯がないとき、描画領域の下端から凡例のベースラインまで。 */
  plotToLegend: 27.5,
  /** The height of one label of a vertical value axis, as a multiple of the text size. All labels of the axis have to fit in the plot. */
  tickLabelHeight: 1.22,
  /** The smallest distance between two labels of a horizontal value axis, as a multiple of the text size. */
  horizontalTickSpacing: 3.34,
  /** The margin on each side of zero that has values, as a share of the range from the lowest to the highest value and zero. */
  headroom: 0.05,
  /** The smallest distance between two ticks of the axes that were not compared with PowerPoint, as a multiple of the text size. */
  minTickSpacing: 2.5,
  /** 円の凡例の行の間隔と、凡例と円の描画領域の間。凡例の行の中心は描画領域の中心より下（pt）。 */
  pieLegendRow: 20.5,
  pieLegendGap: 15.7,
  pieLegendCenter: 3.55,
  /** 以下はPowerPointの参照PDFと比べていない近似。凡例のない図の下端の、枠の下端からの位置。 */
  noLegendBaseline: -8.7,
  /** 軸ラベルの帯の幅（軸の文字の大きさに対する倍率）。 */
  axisTitleBand: 1.6,
  /** 上の凡例の帯の高さ（軸の文字の大きさに対する倍率）。 */
  topLegendBand: 1.8,
  /** 点や棒の端からデータラベルまで。 */
  labelGap: 4,
} as const;

const round = (v: number) => Math.round(v * 1000) / 1000;
/** What a mark of the chart stands for, in its data-part. The editor selects such a part. */
const seriesPart = (index: number) => `series:${index}`;
const pointPart = (index: number) => `point:${index}`;
/** The values without the empty cells, for the range of an axis, which needs at least one. */
const numbers = (values: readonly (number | null)[]): number[] => {
  const present = values.filter((value) => value !== null);
  return present.length ? present : [0];
};
/** Math.min and Math.max, for more values than a call takes. */
const lowest = (values: readonly number[]) => values.reduce((a, b) => Math.min(a, b));
const highest = (values: readonly number[]) => values.reduce((a, b) => Math.max(a, b));
/**
 * Every how many categories get their name, where the names would lie on each other. How PowerPoint thins them out was not
 * compared yet, so the charts that documents could hold before keep their look.
 */
const labelStep = (count: number, spacing: number, needed: number) => (count > 100 ? Math.max(1, Math.ceil(needed / spacing)) : 1);
/** The runs of points between empty cells, since a line stops at one and goes on after it. */
function runs<T>(points: readonly (T | null)[]): T[][] {
  const all: T[][] = [[]];
  for (const point of points)
    if (point === null) all.push([]);
    else all.at(-1)!.push(point);
  return all.filter((run) => run.length);
}

/** 文字の幅の見積もり（pt）。描画前に測れないので、軸の文字の幅だけを字種から見積もる（数字はCalibriの幅）。 */
function textWidth(text: string, size: number): number {
  let em = 0;
  for (const char of text) {
    const code = char.codePointAt(0)!;
    em += code > 0x2e80 ? 1 : /[0-9]/.test(char) ? 0.507 : /[.,:;'|!il]/.test(char) ? 0.252 : /[-()]/.test(char) ? 0.306 : 0.56;
  }
  return em * size;
}
const eastAsian = (text: string) => [...text].some((char) => char.codePointAt(0)! > 0x2e80);

/** PowerPoint divides the range of an automatic axis, with its margins, into at most this many steps. */
const MAX_AUTOMATIC_STEPS = 10;

/**
 * The automatic value axis of columns, lines and areas: the finest step of 1, 2 or 5 times a power of ten whose labels fit.
 * Measured in PowerPoint 16.0 on 220 charts, with plots 11 to 494 pt high and about 100 to 830 pt wide.
 */
function automaticAxis(values: number[], fits: (steps: number) => boolean): Axis {
  const lowestValue = Math.min(0, lowest(values)),
    highestValue = Math.max(0, highest(values));
  const margin = (highestValue - lowestValue) * LAYOUT.headroom;
  const lo = lowestValue && lowestValue - margin,
    hi = lowestValue === highestValue ? 1 : highestValue && highestValue + margin;
  // Labels that do not fit even with one step on each side of zero stay as they are.
  const fewest = (lo < 0 ? 1 : 0) + (hi > 0 ? 1 : 0);
  const span = hi - lo;
  let exponent = Math.floor(Math.log10(span)) - 1;
  for (let i = 0; i < 40; i++, exponent++)
    for (const unit of [1, 2, 5]) {
      const step = unit * 10 ** exponent;
      if (span / step > MAX_AUTOMATIC_STEPS + 1e-9) continue;
      const { min, max } = widened(lo, hi, step);
      const steps = Math.round((max - min) / step);
      if (steps <= fewest || fits(steps)) return { min, max, step };
    }
  return { min: lo, max: hi, step: span };
}

/** The range up to the next multiples of the step. A value that is a multiple itself must not gain a step from rounding, and -0 becomes 0. */
const widened = (lo: number, hi: number, step: number) => ({
  min: Math.floor(lo / step + 1e-9) * step + 0,
  max: Math.ceil(hi / step - 1e-9) * step + 0,
});

export function valueAxis(values: number[], height: number, textSize: number): Axis {
  return automaticAxis(values, (steps) => (steps + 1) * LAYOUT.tickLabelHeight * textSize <= height);
}

const horizontalValueAxis = (values: number[], width: number, spacing: number) =>
  automaticAxis(values, (steps) => width / steps >= spacing);

/** The axis of bubble and radar charts, whose steps follow from the distance of the ticks alone. */
function spacedAxis(values: number[], length: number, minSpacing: number, headroom: number): Axis {
  const lo = Math.min(0, lowest(values)) * (1 + headroom);
  let hi = Math.max(0, highest(values)) * (1 + headroom);
  if (lo === 0 && hi === 0) hi = 1;
  return axisRange(lo, hi, length, minSpacing);
}

function axisRange(lo: number, hi: number, length: number, minSpacing: number): Axis {
  const span = hi - lo;
  let exponent = Math.floor(Math.log10(span)) - 2;
  for (let i = 0; i < 40; i++, exponent++)
    for (const unit of [1, 2, 5]) {
      const step = unit * 10 ** exponent;
      const { min, max } = widened(lo, hi, step);
      if (length / Math.max(1, Math.round((max - min) / step)) >= minSpacing) return { min, max, step };
    }
  return { min: lo, max: hi, step: span };
}

/** 散布図の値軸。正負・狭い値域と大小2サイズのPowerPoint出力で確認した自動範囲。 */
function scatterAxis(values: number[], intervals: number): Axis {
  let lo = lowest(values),
    hi = highest(values);
  if (lo >= 0 && lo <= (hi * 5) / 6) lo = 0;
  if (hi <= 0 && hi >= (lo * 5) / 6) hi = 0;
  if (lo === hi) {
    if (lo > 0) lo = 0;
    else if (hi < 0) hi = 0;
    else hi = 1;
  }
  const padding = (hi - lo) * 0.1;
  // 先に値域から刻みを選び、その後に余白を取る。余白込みで刻みを選ぶと小さい図で一段粗くなる。
  const target = (hi - lo) / Math.max(1, intervals);
  const power = 10 ** Math.floor(Math.log10(target));
  const step = [1, 2, 5, 10].find((unit) => unit * power >= target - 1e-9)! * power;
  return {
    min: lo === 0 ? 0 : Math.floor((lo - padding) / step + 1e-9) * step,
    max: hi === 0 ? 0 : Math.ceil((hi + padding) / step - 1e-9) * step,
    step,
  };
}

/** 目盛りの文字。小数の桁数は刻みから決め、末尾の0を落とす（0.5刻みなら 0、0.5、1、1.5）。 */
export function axisLabel(value: number, step: number): string {
  const decimals = Math.max(0, Math.min(10, -Math.floor(Math.log10(step) + 1e-9)));
  const text = value.toFixed(decimals);
  const trimmed = text.includes(".") ? text.replace(/\.?0+$/, "") : text;
  return trimmed === "-0" ? "0" : trimmed;
}

// 描画資源の上限。PowerPointの目盛り間隔を近似する値ではない。
const MAX_AXIS_TICKS = 1000;

/** 軸の指定で自動の範囲と刻みを置き換える。範囲だけの指定なら、その範囲で刻みを選び直す。 */
function fixedAxis(auto: Axis, axis: ChartData["valueAxis"], length: number, spacing: number): Axis {
  if (!axis || (axis.min === undefined && axis.max === undefined && axis.majorUnit === undefined)) return auto;
  const min = axis.min ?? Math.min(auto.min, (axis.max ?? auto.max) - auto.step);
  const max = axis.max ?? Math.max(auto.max, min + auto.step);
  if (axis.majorUnit !== undefined) {
    // 文書の刻みは保持し、過密な目盛りだけを間引く。極小値で除算がInfinityになっても配列やループを膨らませない。
    const intervals = (max - min) / axis.majorUnit;
    if (intervals <= MAX_AXIS_TICKS - 1) return { min, max, step: axis.majorUnit };
    const multiple = Math.ceil(intervals / (MAX_AXIS_TICKS - 1));
    const step = Number.isFinite(multiple) ? axis.majorUnit * multiple : (max - min) / (MAX_AXIS_TICKS - 1);
    return { min, max, step };
  }
  const span = max - min;
  let exponent = Math.floor(Math.log10(span)) - 2;
  for (let i = 0; i < 40; i++, exponent++)
    for (const unit of [1, 2, 5]) {
      const step = unit * 10 ** exponent;
      if (length / Math.max(1, Math.floor(span / step + 1e-9)) >= spacing) return { min, max, step };
    }
  return { min, max, step: span };
}

export function renderChart(element: Pick<ChartElement, "frame" | "data">, doc: Document, theme: Theme): SVGSVGElement {
  const chart = drawnChart(element.data);
  const width = element.frame.cx / EMU_PER_POINT,
    height = element.frame.cy / EMU_PER_POINT;
  const svg = doc.createElementNS("http://www.w3.org/2000/svg", "svg");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  // 座標は枠と同じ縦横比なので、既定（縦横同じ倍率）で枠にちょうど合う。
  svg.setAttribute("width", "100%");
  svg.setAttribute("height", "100%");
  svg.setAttribute("role", "img");
  svg.setAttribute("aria-label", chart.title || "グラフ");
  const add = (tag: string, attrs: Record<string, string | number>, text?: string) => {
    const node = doc.createElementNS(svg.namespaceURI, tag);
    // 数値は小数3桁にそろえる。PNG出力の従来の方式は計算値（小数3桁のpx）を書き込むので、同じ値で描かせる。
    for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, typeof v === "number" ? String(Math.round(v * 1000) / 1000) : v);
    if (text !== undefined) node.textContent = text;
    if (part) node.setAttribute("data-part", part);
    svg.append(node);
    return node;
  };
  /** What the shapes to come stand for, so that an editor can tell which series or slice a person pressed. */
  let part: string | undefined;
  const textSize = CHART_STYLE.textSize / 100,
    titleSize = CHART_STYLE.titleSize / 100;
  // 欧文の書体がなければ和文の書体より先に Calibri で描く（数字・欧文の幅をPowerPointに合わせる）。
  const font = `${cssFontFamily(theme.fonts.minor.latin).replace(", sans-serif", "")}, ${cssFontFamily(theme.fonts.minor.eastAsian)}`;
  const textColor = cssColor(CHART_STYLE.textColor, theme),
    gridColor = cssColor(CHART_STYLE.gridColor, theme),
    gridWidth = CHART_STYLE.gridWidth / EMU_PER_POINT;
  const label = (x: number, y: number, text: string, anchor = "middle", size = textSize, fill = textColor) =>
    add("text", { x, y, fill, "font-family": font, "font-size": size, "text-anchor": anchor }, text);
  // 軸ラベルは左へ90度回して、(x, y)を中心に置く（書き出しの rot="-5400000"）。
  const verticalLabel = (x: number, y: number, text: string) =>
    add(
      "text",
      {
        x,
        y,
        fill: textColor,
        "font-family": font,
        "font-size": textSize,
        "text-anchor": "middle",
        transform: `rotate(-90 ${round(x)} ${round(y)})`,
      },
      text,
    );
  const insideColor = cssColor({ kind: "theme", value: "lt1" }, theme);
  // データラベルは系列の上に描く。系列を描き終えてからまとめて足す。
  const pendingLabels: (() => void)[] = [];
  const later = (draw: () => void) => {
    const of = part;
    pendingLabels.push(() => {
      part = of;
      draw();
      part = undefined;
    });
  };
  const dataLabel = (
    series: ChartData["series"][number],
    x: number,
    y: number,
    text: string,
    anchor = "middle",
    size = textSize,
    fill = textColor,
    keyColor = cssColor(series.color, theme),
  ) => {
    label(x, y, text, anchor, size, fill).setAttribute("data-label-series", series.name);
    if (chartSeriesLabels(chart, series)?.legendKey) {
      const textLength = textWidth(text, size);
      const start = x - (anchor === "end" ? textLength : anchor === "middle" ? textLength / 2 : 0);
      const kind = chartSeriesKind(chart, series);
      const line = kind === "line" || (kind === "radar" && chart.radarStyle !== "filled") || (kind === "scatter" && !!chart.scatterLines);
      const entry = { name: "", color: keyColor, line, marker: kind !== "radar" || chart.radarStyle !== "standard" };
      const count = svg.childElementCount;
      legendEntry(start - keyWidth(entry) - LAYOUT.legendGap, y, entry);
      for (const node of [...svg.children].slice(count)) node.setAttribute("data-label-key", series.name);
    }
  };
  const pointLabel = (x: number, y: number, text: string, kind: ChartData["kind"], series: ChartData["series"][number]) => {
    const position = chartLabelPosition(chart, kind, series);
    const gap = LAYOUT.labelGap + CHART_STYLE.markerSize / 2;
    const middle = y + LAYOUT.tickBaseline * textSize;
    later(() => {
      if (position === "above") dataLabel(series, x, y - gap, text);
      else if (position === "below") dataLabel(series, x, y + gap + textSize * 0.8, text);
      else if (position === "left") dataLabel(series, x - gap, middle, text, "end");
      else if (position === "center") dataLabel(series, x, middle, text);
      else dataLabel(series, x + gap, middle, text, "start");
    });
  };
  /** 棒のラベル。start・end は値の方向の端の座標、cross はそれと直交する方向の中心。 */
  const barLabel = (start: number, end: number, cross: number, text: string, sideways: boolean, series: ChartData["series"][number]) => {
    const position = chartLabelPosition(chart, "bar", series);
    const fill = chartLabelInside("bar", position) ? insideColor : textColor;
    const direction = end === start ? (sideways ? 1 : -1) : Math.sign(end - start);
    later(() => {
      if (sideways) {
        const baseline = cross + LAYOUT.tickBaseline * textSize;
        const outward = direction > 0 ? "start" : "end",
          inward = direction > 0 ? "end" : "start";
        if (position === "outsideEnd") dataLabel(series, end + direction * LAYOUT.labelGap, baseline, text, outward, textSize, fill);
        else if (position === "insideEnd") dataLabel(series, end - direction * LAYOUT.labelGap, baseline, text, inward, textSize, fill);
        else if (position === "insideBase") dataLabel(series, start + direction * LAYOUT.labelGap, baseline, text, outward, textSize, fill);
        else dataLabel(series, (start + end) / 2, baseline, text, "middle", textSize, fill);
        return;
      }
      const half = textSize * 0.5 + LAYOUT.labelGap / 2;
      const center =
        position === "outsideEnd"
          ? end + direction * half
          : position === "insideEnd"
            ? end - direction * half
            : position === "insideBase"
              ? start + direction * half
              : (start + end) / 2;
      dataLabel(series, cross, center + LAYOUT.tickBaseline * textSize, text, "middle", textSize, fill);
    });
  };
  const flushLabels = () => {
    for (const draw of pendingLabels) draw();
  };

  let top: number = LAYOUT.padding;
  if (chart.title) {
    label(width / 2, LAYOUT.titleBaseline * (titleSize / 18.62), chart.title, "middle", titleSize);
    top = LAYOUT.titleBaseline * (titleSize / 18.62) + LAYOUT.titlePlotGap;
  }
  const circularChart = isCircularChart(chart.kind);
  const legend = chart.legend ?? (circularChart ? "right" : "bottom");
  let right = width - LAYOUT.padding;
  /** 凡例と軸ラベルを除いた、左端からの内側の位置。 */
  let edge = 0;
  const pointColor = (i: number) => cssColor(chartPointColor(chart.series[0]!, i), theme);
  const circular = circularChart;
  const seriesKind = (s: ChartData["series"][number]) => chartSeriesKind(chart, s);
  const entries = circular
    ? chart.categories.map((name, i) => ({ name, color: pointColor(i), line: false }))
    : chart.series.map((s) => {
        const k = seriesKind(s);
        // 線で描く系列の凡例の見本は線とその中央のマーカー、それ以外は四角。
        const line = k === "line" || (k === "radar" && chart.radarStyle !== "filled") || (k === "scatter" && !!chart.scatterLines);
        return { name: s.name, color: cssColor(s.color, theme), line, marker: k !== "radar" || chart.radarStyle !== "standard" };
      });
  const keyWidth = (entry: { line: boolean }) => (entry.line ? LAYOUT.legendLine : LAYOUT.legendSwatch);
  const entryWidth = (entry: { name: string; line: boolean }) => keyWidth(entry) + LAYOUT.legendGap + textWidth(entry.name, textSize);
  const legendEntry = (x: number, baseline: number, entry: { name: string; color: string; line: boolean; marker?: boolean }) => {
    const center = baseline - LAYOUT.legendSwatchCenter * textSize;
    if (entry.line) {
      add("line", {
        x1: x,
        y1: center,
        x2: x + keyWidth(entry),
        y2: center,
        stroke: entry.color,
        "stroke-width": CHART_STYLE.lineWidth / EMU_PER_POINT,
        "stroke-linecap": "round",
      });
      if (entry.marker !== false)
        add("circle", { cx: x + keyWidth(entry) / 2, cy: center, r: CHART_STYLE.markerSize / 2, fill: entry.color });
    } else if (chart.kind === "scatter" || chart.kind === "bubble")
      add("circle", { cx: x + keyWidth(entry) / 2, cy: center, r: CHART_STYLE.markerSize / 2, fill: entry.color });
    else
      add("rect", {
        x,
        y: center - LAYOUT.legendSwatch / 2,
        width: LAYOUT.legendSwatch,
        height: LAYOUT.legendSwatch,
        fill: entry.color,
      });
    if (entry.name) label(x + keyWidth(entry) + LAYOUT.legendGap, baseline, entry.name, "start");
  };

  const entryPart = (i: number) => (circular ? pointPart(i) : seriesPart(i));
  const legendRow = (baseline: number) => {
    const total = entries.reduce((n, e) => n + entryWidth(e), 0) + LAYOUT.legendItemGap * (entries.length - 1);
    let x = width / 2 - total / 2;
    for (const [i, entry] of entries.entries()) {
      part = entryPart(i);
      legendEntry(x, baseline, entry);
      x += entryWidth(entry) + LAYOUT.legendItemGap;
    }
    part = undefined;
  };
  /** 左右の凡例は縦に並べ、描画領域を狭めて帯を取る（overlay="0"）。 */
  const legendColumn = (side: "left" | "right", bottom: number) => {
    const legendWidth = Math.max(...entries.map((e) => entryWidth(e)));
    const legendLeft = side === "right" ? right - legendWidth : LAYOUT.padding;
    const center = (top + bottom) / 2 + LAYOUT.pieLegendCenter;
    entries.forEach((entry, i) => {
      part = entryPart(i);
      legendEntry(legendLeft, center + (i - (entries.length - 1) / 2) * LAYOUT.pieLegendRow, entry);
    });
    part = undefined;
    if (side === "right") right = legendLeft - LAYOUT.pieLegendGap;
    else edge = legendLeft + legendWidth + LAYOUT.pieLegendGap - LAYOUT.tickLabelLeft;
  };
  if (legend === "top") {
    legendRow(top + textSize);
    top += textSize * LAYOUT.topLegendBand;
  }

  if (circular) {
    // 円は描画領域の高さいっぱい。
    const bottom = height - LAYOUT.padding - (legend === "bottom" ? textSize * LAYOUT.topLegendBand : 0);
    if (legend === "left" || legend === "right") legendColumn(legend, bottom);
    if (legend === "bottom") legendRow(height - LAYOUT.legendBaseline);
    const leftLimit = edge ? edge + LAYOUT.tickLabelLeft : LAYOUT.padding;
    const pieSeries = chart.series[0]!;
    // A negative value has a slice of its size, as in PowerPoint, and an empty cell has none.
    const values = pieSeries.values.map((value) => Math.abs(value ?? 0)),
      total = values.reduce((a, b) => a + b, 0);
    const pieLabels = chartSeriesLabels(chart, pieSeries);
    const pieLabelPosition = chartLabelPosition(chart, chart.kind, pieSeries);
    const outside = !!pieLabels && pieLabelPosition === "outsideEnd";
    const labelTexts = pieSeries.values.map((value, i) => chartLabelText(chart, value ?? 0, i, total, pieSeries));
    // 外側のラベルの分だけ円を小さくする。
    const reserve = outside ? Math.max(...labelTexts.map((t) => textWidth(t, textSize))) + LAYOUT.labelGap : 0;
    const cx = (leftLimit + right) / 2,
      cy = (top + bottom) / 2,
      r = Math.max(0, Math.min(right - leftLimit - reserve * 2, bottom - top - (outside ? textSize * 2.4 : 0))) / 2;
    // ドーナツの穴の半径。PowerPointの holeSize は直径の割合。
    const inner = chart.kind === "doughnut" ? (r * (chart.holeSize ?? 50)) / 100 : 0;
    const point = (radius: number, a: number) => `${cx + radius * Math.cos(a)} ${cy + radius * Math.sin(a)}`;
    // 最初の扇は12時の位置から時計回り（書き出しの firstSliceAng="0"）。
    let angle = -Math.PI / 2;
    values.forEach((value, i) => {
      if (!value) return;
      part = pointPart(i);
      const end = angle + (value / total) * Math.PI * 2;
      const large = end - angle > Math.PI ? 1 : 0;
      if (value === total && inner)
        add("path", {
          d: `M ${cx - r} ${cy} A ${r} ${r} 0 1 1 ${cx + r} ${cy} A ${r} ${r} 0 1 1 ${cx - r} ${cy} Z M ${cx - inner} ${cy} A ${inner} ${inner} 0 1 0 ${cx + inner} ${cy} A ${inner} ${inner} 0 1 0 ${cx - inner} ${cy} Z`,
          fill: pointColor(i),
          "fill-rule": "evenodd",
        });
      else if (value === total) add("circle", { cx, cy, r, fill: pointColor(i) });
      else if (inner)
        add("path", {
          d: `M ${point(r, angle)} A ${r} ${r} 0 ${large} 1 ${point(r, end)} L ${point(inner, end)} A ${inner} ${inner} 0 ${large} 0 ${point(inner, angle)} Z`,
          fill: pointColor(i),
        });
      else
        add("path", {
          d: `M ${cx} ${cy} L ${point(r, angle)} A ${r} ${r} 0 ${large} 1 ${point(r, end)} Z`,
          fill: pointColor(i),
        });
      if (pieLabels && value) {
        const middle = (angle + end) / 2;
        const cos = Math.cos(middle),
          sin = Math.sin(middle);
        const distance = inner ? (r + inner) / 2 : pieLabelPosition === "center" ? r / 2 : outside ? r + LAYOUT.labelGap : r * 0.75;
        const x = cx + distance * cos,
          y = cy + distance * sin + LAYOUT.tickBaseline * textSize;
        const anchor = !outside || Math.abs(cos) < 0.1 ? "middle" : cos > 0 ? "start" : "end";
        const fill = chartLabelInside(chart.kind, pieLabelPosition) ? insideColor : textColor;
        later(() => dataLabel(pieSeries, x, y, labelTexts[i]!, anchor, textSize, fill, pointColor(i)));
      }
      angle = end;
    });
    part = undefined;
    flushLabels();
    return svg;
  }

  // 下の凡例は横に並べて中央に置き、描画領域を狭めて帯を取る（書き出しの legendPos="b"・overlay="0"）。
  // 凡例がないときも、同じ式で描画領域の下端が決まるように仮の基準線を持つ。
  const horizontalBars = chart.direction === "horizontal";
  const categoryAxis = chart.categoryAxis,
    primaryAxis = chart.valueAxis,
    secondAxisOptions = chart.secondaryValueAxis;
  const bottomTitle = horizontalBars ? primaryAxis?.title : categoryAxis?.title,
    leftTitle = horizontalBars ? categoryAxis?.title : primaryAxis?.title;
  const titleBand = textSize * LAYOUT.axisTitleBand;
  if (legend === "bottom") legendRow(height - LAYOUT.legendBaseline);
  const legendBaseline =
    (legend === "bottom" ? height - LAYOUT.legendBaseline : height - LAYOUT.noLegendBaseline) - (bottomTitle ? titleBand : 0);
  if (legend === "left" || legend === "right") legendColumn(legend, legendBaseline - LAYOUT.plotToLegend);
  /** 軸の図の左側に残す幅（凡例と軸ラベル）。 */
  const labelsLeft = () => edge + LAYOUT.tickLabelLeft + (leftTitle ? titleBand : 0);
  /** 左右の凡例を除いた、図の右の限界。 */
  const frameRight = right + LAYOUT.padding;
  const axisTitles = (plotTop: number, plotBottom: number, plotLeft: number, plotRight: number) => {
    if (leftTitle) verticalLabel(edge + LAYOUT.tickLabelLeft + textSize * 0.9, (plotTop + plotBottom) / 2, leftTitle);
    if (bottomTitle) label((plotLeft + plotRight) / 2, legendBaseline - LAYOUT.categoryToLegend.latin + textSize * 1.4, bottomTitle);
  };
  if (chart.kind === "radar")
    return renderRadar(chart, {
      dataLabel,
      mark: (series) => {
        part = series === undefined ? undefined : seriesPart(series);
      },
      svg,
      add,
      label,
      theme,
      textSize,
      gridColor,
      gridWidth,
      top,
      left: edge ? edge + LAYOUT.tickLabelLeft : LAYOUT.padding,
      right,
      bottom: legendBaseline - LAYOUT.plotToLegend,
    });
  const lineWidth = CHART_STYLE.lineWidth / EMU_PER_POINT,
    radius = CHART_STYLE.markerSize / 2;
  const tickLabelsOf = (axis: Axis, percent = false, format?: string) =>
    Array.from({ length: Math.floor((axis.max - axis.min) / axis.step + 1e-9) + 1 }, (_, i) =>
      format
        ? formatChartNumber(axis.min + i * axis.step, format)
        : percent
          ? `${axisLabel((axis.min + i * axis.step) * 100, axis.step * 100)}%`
          : axisLabel(axis.min + i * axis.step, axis.step),
    );
  const clamp = (v: number, axis: Axis) => Math.min(Math.max(v, axis.min), axis.max);
  const widest = (labels: string[]) => Math.max(...labels.map((t) => textWidth(t, textSize)));
  const script = chart.categories.some(eastAsian) ? "eastAsian" : "latin";

  if (chart.kind === "scatter" || chart.kind === "bubble") {
    // 散布図: 下に数の軸（X）、左に値の軸（Y）。目盛り線はYだけ（書き出しと同じ）。
    const xsOf = (s: ChartData["series"][number]) => s.xValues ?? chart.xValues ?? chart.categories.map((_, i) => i + 1);
    const xs = numbers(chart.series.flatMap(xsOf));
    const ys = numbers(chart.series.flatMap((s) => s.values));
    const bubble = chart.kind === "bubble";
    const bubbleScale = (chart.bubbleScale ?? 100) / 100;
    // バブルの自動軸は中心だけでなく直径を収める。50〜300%のPowerPoint出力で範囲を確認。
    const bubbleExtent = (values: number[]) => {
      const min = lowest(values),
        max = highest(values);
      const padding = ((Math.max(0, max) - Math.min(0, min)) * bubbleScale) / 6;
      return [min - padding, max + padding];
    };
    const xValues = bubble ? bubbleExtent(xs) : xs;
    const yValues = bubble ? bubbleExtent(ys) : ys;
    const crossesInside = lowest(yValues) < 0;
    if (!chart.title) top = textSize;
    const bottom =
      legend === "none" && !bottomTitle
        ? height - textSize * (crossesInside ? 1.05 : 2.4)
        : categoryAxis?.hidden
          ? legendBaseline - LAYOUT.plotToLegend
          : legendBaseline - LAYOUT.categoryToLegend.latin - LAYOUT.categoryBaseline.latin;
    const yLength = Math.max(1, bottom - top);
    const yAxis = fixedAxis(
      bubble ? spacedAxis(yValues, yLength, LAYOUT.minTickSpacing * textSize, 0) : scatterAxis(ys, 5),
      primaryAxis,
      yLength,
      LAYOUT.minTickSpacing * textSize,
    );
    const yLabels = tickLabelsOf(yAxis, false, primaryAxis?.numberFormat);
    let tickRight = labelsLeft() + (primaryAxis?.hidden ? 0 : widest(yLabels));
    let left = tickRight + LAYOUT.tickGap;
    const plotWidth = Math.max(1, right - left),
      plotHeight = Math.max(1, bottom - top);
    const xSpacing = bubble ? horizontalSpacing(xs, textSize) : Math.max(textSize * 3.8, plotWidth / 8);
    const xAxis = fixedAxis(
      bubble ? spacedAxis(xValues, plotWidth, xSpacing, 0) : scatterAxis(xs, Math.min(8, width / (textSize * 5))),
      categoryAxis,
      plotWidth,
      xSpacing,
    );
    const xLabels = tickLabelsOf(xAxis, false, categoryAxis?.numberFormat);
    right -= textWidth(xLabels.at(-1)!, textSize) / 2;
    if (xAxis.min < 0 && xAxis.max >= 0) {
      left = LAYOUT.padding + textWidth(xLabels[0]!, textSize) / 2;
      tickRight = left + (-xAxis.min / (xAxis.max - xAxis.min)) * (right - left) - LAYOUT.tickGap;
    }
    right = fitRight(right, frameRight, xLabels.at(-1)!, textSize);
    const plotRight = right;
    const y = (v: number) => bottom - ((clamp(v, yAxis) - yAxis.min) / (yAxis.max - yAxis.min)) * plotHeight;
    const px = (v: number) => left + ((clamp(v, xAxis) - xAxis.min) / (xAxis.max - xAxis.min)) * (plotRight - left);
    yLabels.forEach((text, i) => {
      const py = y(yAxis.min + i * yAxis.step);
      if (primaryAxis?.gridlines ?? true)
        add("line", { x1: left, y1: py, x2: right, y2: py, stroke: gridColor, "stroke-width": gridWidth });
      if (!primaryAxis?.hidden) label(tickRight, py + LAYOUT.tickBaseline * textSize, text, "end");
    });
    const axisY = y(Math.min(Math.max(0, yAxis.min), yAxis.max));
    add("line", { x1: left, y1: axisY, x2: right, y2: axisY, stroke: gridColor, "stroke-width": gridWidth });
    for (const [i, text] of xLabels.entries()) {
      const at = px(xAxis.min + i * xAxis.step);
      if (categoryAxis?.gridlines) add("line", { x1: at, y1: top, x2: at, y2: bottom, stroke: gridColor, "stroke-width": gridWidth });
      if (!categoryAxis?.hidden) label(at, axisY + LAYOUT.categoryBaseline.latin, text);
    }
    axisTitles(top, bottom, left, plotRight);
    const maximumBubbleSize =
      chart.kind === "bubble"
        ? Math.max(
            0,
            ...chart.series.flatMap((s) => numbers(s.bubbleSizes ?? []).filter((v) => v > 0 || chart.showNegativeBubbles)).map(Math.abs),
          )
        : 0;
    for (const [si, series] of chart.series.entries()) {
      part = seriesPart(si);
      const color = cssColor(series.color, theme);
      const xs = xsOf(series);
      const points = series.values.map((value, i) => (value === null || xs[i] === null ? null : { x: px(xs[i]!), y: y(value), i, value }));
      if (chart.scatterLines)
        for (const run of runs(points))
          add("polyline", {
            points: run.map((point) => `${round(point.x)},${round(point.y)}`).join(" "),
            fill: "none",
            stroke: color,
            "stroke-width": lineWidth,
            "stroke-linejoin": "round",
            "stroke-linecap": "round",
          });
      for (const { x, y, i, value } of points.filter((point) => point !== null)) {
        let pointRadius = radius;
        if (chart.kind === "bubble") {
          const size = series.bubbleSizes?.[i] ?? 0;
          if (size === 0 || (size < 0 && !chart.showNegativeBubbles) || chart.bubbleScale === 0) continue;
          // 最大径はプロット短辺を基準に倍率へ追従する。PowerPointの50〜300%と固定軸で比較。
          // 自動軸と立体効果は引き続き近似として診断する。
          const ratio = maximumBubbleSize ? Math.abs(size) / maximumBubbleSize : 0;
          pointRadius = (Math.min(plotRight - left, plotHeight) * bubbleScale) / (6 + 2 * bubbleScale);
          pointRadius *= chart.bubbleSizeRepresents === "w" ? ratio : Math.sqrt(ratio);
        }
        // 比率から求めた半径は小さい正数もある。座標用の0.001丸めで0へ落とさない。
        const inverted = bubble && series.bubbleInvertIfNegative && (series.bubbleSizes?.[i] ?? 0) < 0;
        const texture = bubble && series.bubble3D ? bubbleTexture(doc, inverted ? "FFFFFF" : resolveColor(series.color, theme)) : undefined;
        add("circle", {
          cx: x,
          cy: y,
          r: bubble ? String(pointRadius) : pointRadius,
          fill: texture ? "none" : inverted ? "#FFFFFF" : color,
          ...(inverted ? { stroke: "#000000", "stroke-width": 0.5 } : {}),
        });
        if (texture)
          add("image", {
            href: texture,
            x: x - pointRadius,
            y: y - pointRadius,
            width: pointRadius * 2,
            height: pointRadius * 2,
            opacity: (series.color.alpha ?? 100000) / 100000,
          });
        if (chartSeriesLabels(chart, series)) pointLabel(x, y, chartLabelText(chart, value, i, undefined, series), chart.kind, series);
      }
    }
    part = undefined;
    flushLabels();
    return svg;
  }

  // 棒・折れ線・面と、その複合。重ね方はグラフの種類と同じ種類の系列に使い、値の軸ごとに重ねる。
  const percent = chart.grouping === "percentStacked";
  const stackedKind = chart.grouping === "stacked" || percent ? chart.kind : undefined;
  const groups = [false, true].map((secondary) => {
    const series = chart.series.filter((s) => !!s.secondaryAxis === secondary);
    const stacked = series.filter((s) => seriesKind(s) === stackedKind);
    // 重ねる系列の、分類ごとの正・負の累計。100%積み上げは分類ごとの絶対値の合計で割る。
    const totals = chart.categories.map((_, i) => stacked.reduce((n, s) => n + Math.abs(s.values[i] ?? 0), 0));
    const scale = (v: number, i: number) => (percent ? (totals[i] ? v / totals[i]! : 0) : v);
    // An empty cell has no high end: nothing is drawn there. An area goes down to 0 instead, as in PowerPoint.
    const ranges = new Map<ChartData["series"][number], { low: number[]; high: (number | null)[] }>();
    const cells = (s: ChartData["series"][number]) => (seriesKind(s) === "area" ? s.values.map((value) => value ?? 0) : s.values);
    const positive = chart.categories.map(() => 0),
      negative = chart.categories.map(() => 0);
    for (const s of stacked) {
      const low: number[] = [],
        high: (number | null)[] = [];
      cells(s).forEach((raw, i) => {
        const v = scale(raw ?? 0, i);
        // 面と折れ線は正負を分けずに累計する（PowerPointの積み上げ面・折れ線と同じ）。棒は正負を別に積む。
        const base = stackedKind === "bar" ? (v >= 0 ? positive : negative) : positive;
        low.push(base[i]!);
        base[i]! += v;
        high.push(raw === null ? null : base[i]!);
      });
      ranges.set(s, { low, high });
    }
    for (const s of series) if (!ranges.has(s)) ranges.set(s, { low: s.values.map(() => 0), high: cells(s) });
    const values = series.flatMap((s) => [...numbers(ranges.get(s)!.high), ...ranges.get(s)!.low]);
    return { series, ranges, values, percent: percent && stacked.length > 0 };
  });
  const [primary, secondary] = groups as [(typeof groups)[0], (typeof groups)[0]];
  const horizontal = chart.direction === "horizontal";
  const primaryValues = primary.series.length ? primary.values : secondary.values;
  const primaryPercent = primary.series.length ? primary.percent : secondary.percent;

  if (horizontal) {
    // 横棒: 分類を左に下から順に、値の軸を下に置く（PowerPointの横棒の既定の向き）。
    const bottom = primaryAxis?.hidden
      ? legendBaseline - LAYOUT.plotToLegend
      : legendBaseline - LAYOUT.categoryToLegend.latin - LAYOUT.categoryBaseline.latin;
    const categoryRight = labelsLeft() + (categoryAxis?.hidden ? 0 : widest(chart.categories));
    let left = categoryRight + LAYOUT.tickGap;
    const plotWidth = Math.max(1, right - left);
    const spacing = barSpacing(primaryValues, textSize);
    const axis = fixedAxis(
      primaryPercent ? percentAxis(primaryValues, plotWidth, textSize, true) : horizontalValueAxis(primaryValues, plotWidth, spacing),
      primaryAxis,
      plotWidth,
      spacing,
    );
    const valueLabels = tickLabelsOf(axis, primaryPercent, primaryAxis?.numberFormat);
    right = fitRight(right, frameRight, valueLabels.at(-1)!, textSize);
    const secondAxis =
      primary.series.length && secondary.series.length
        ? fixedAxis(
            secondary.percent
              ? percentAxis(secondary.values, plotWidth, textSize, true)
              : horizontalValueAxis(secondary.values, plotWidth, barSpacing(secondary.values, textSize)),
            secondAxisOptions,
            plotWidth,
            barSpacing(secondary.values, textSize),
          )
        : undefined;
    const secondLabels = secondAxis ? tickLabelsOf(secondAxis, secondary.percent, secondAxisOptions?.numberFormat) : [];
    if (secondAxis) {
      right = fitRight(right, frameRight, secondLabels.at(-1)!, textSize);
      // 上側の第2軸の数字を、題名と描画領域の間に置く。
      top += LAYOUT.categoryBaseline.latin;
      if (secondAxisOptions?.title) {
        label((left + right) / 2, top - textSize * (LAYOUT.tickBaseline + 1.3), secondAxisOptions.title);
        top += titleBand;
      }
    }
    const plotRight = right;
    if (axis.min < 0) {
      // The names stand left of zero inside the plot, so the plot only needs room for its first label, or for names that reach further.
      const zeroShare = Math.min(1, -axis.min / (axis.max - axis.min));
      const first = labelsLeft() - LAYOUT.tickLabelLeft + LAYOUT.padding + textWidth(valueLabels[0]!, textSize) / 2;
      left = zeroShare < 1 ? Math.max(first, (left - zeroShare * plotRight) / (1 - zeroShare)) : first;
    }
    const px = (v: number) => left + ((clamp(v, axis) - axis.min) / (axis.max - axis.min)) * (plotRight - left);
    const px2 = (v: number) =>
      secondAxis ? left + ((clamp(v, secondAxis) - secondAxis.min) / (secondAxis.max - secondAxis.min)) * (plotRight - left) : px(v);
    if (!secondAxisOptions?.hidden)
      secondLabels.forEach((text, i) => {
        label(px2(secondAxis!.min + i * secondAxis!.step), top - textSize * LAYOUT.tickBaseline, text);
      });
    valueLabels.forEach((text, i) => {
      const at = px(axis.min + i * axis.step);
      if (primaryAxis?.gridlines ?? true)
        add("line", { x1: at, y1: top, x2: at, y2: bottom, stroke: gridColor, "stroke-width": gridWidth });
      if (!primaryAxis?.hidden) label(at, bottom + LAYOUT.categoryBaseline.latin, text);
    });
    const zero = px(Math.min(Math.max(0, axis.min), axis.max));
    add("line", { x1: zero, y1: top, x2: zero, y2: bottom, stroke: gridColor, "stroke-width": gridWidth });
    const category = Math.max(1, bottom - top) / chart.categories.length;
    const step = labelStep(chart.categories.length, category, textSize);
    chart.categories.forEach((name, i) => {
      if (categoryAxis?.gridlines) {
        const at = bottom - category * i;
        add("line", { x1: left, y1: at, x2: right, y2: at, stroke: gridColor, "stroke-width": gridWidth });
      }
      if (!categoryAxis?.hidden && i % step === 0)
        later(() => label(zero - LAYOUT.tickGap, bottom - category * (i + 0.5) + LAYOUT.tickBaseline * textSize, name, "end"));
    });
    later(() => axisTitles(top, bottom, left, plotRight));
    const gap = CHART_STYLE.gapWidth / 100;
    for (const [index, group] of groups.entries()) {
      const xx = index ? px2 : px;
      const slots = stackedKind ? 1 : group.series.length;
      const bar = category / (slots + gap);
      group.series.forEach((series, si) => {
        const fill = cssColor(series.color, theme);
        const range = group.ranges.get(series)!;
        part = seriesPart(chart.series.indexOf(series));
        series.values.forEach((value, i) => {
          if (value === null) return;
          const a = xx(range.low[i]!),
            b = xx(range.high[i]!);
          // 1つ目の系列が分類の帯の下端に近い（下から順）。
          const barTop = bottom - category * (i + 1) + (bar * gap) / 2 + (slots - 1 - (stackedKind ? 0 : si)) * bar;
          add("rect", { x: Math.min(a, b), y: barTop, width: Math.abs(b - a), height: bar, fill });
          if (chartSeriesLabels(chart, series))
            barLabel(a, b, barTop + bar / 2, chartLabelText(chart, value, i, undefined, series), true, series);
        });
      });
    }
    part = undefined;
    flushLabels();
    return svg;
  }

  // 値がすべて0以上なら分類の軸の線は描画領域の下端にあり、その下に分類の文字の帯を取る。
  const band = Math.min(0, lowest(primaryValues)) >= 0 && !categoryAxis?.hidden;
  const bottom = band
    ? legendBaseline - LAYOUT.categoryToLegend[script] - LAYOUT.categoryBaseline[script]
    : legendBaseline - LAYOUT.plotToLegend;
  const plotHeight = Math.max(1, bottom - top);
  const minSpacing = LAYOUT.minTickSpacing * textSize;
  const axis = fixedAxis(
    primaryPercent ? percentAxis(primaryValues, plotHeight, textSize) : valueAxis(primaryValues, plotHeight, textSize),
    primaryAxis,
    plotHeight,
    minSpacing,
  );
  const tickLabels = tickLabelsOf(axis, primaryPercent, primaryAxis?.numberFormat);
  const tickRight = labelsLeft() + (primaryAxis?.hidden ? 0 : widest(tickLabels));
  const left = tickRight + LAYOUT.tickGap;
  // 第2軸は右に目盛りの数字を置き、その分だけ描画領域を狭める。目盛り線は第1軸だけ。
  const secondAxis =
    primary.series.length && secondary.series.length
      ? fixedAxis(
          secondary.percent ? percentAxis(secondary.values, plotHeight, textSize) : valueAxis(secondary.values, plotHeight, textSize),
          secondAxisOptions,
          plotHeight,
          minSpacing,
        )
      : undefined;
  const secondLabels = secondAxis ? tickLabelsOf(secondAxis, secondary.percent, secondAxisOptions?.numberFormat) : [];
  const secondTitleBand = secondAxis && secondAxisOptions?.title ? titleBand : 0;
  if (secondAxis)
    right = frameRight - LAYOUT.tickLabelLeft - (secondAxisOptions?.hidden ? 0 : widest(secondLabels)) - LAYOUT.tickGap - secondTitleBand;
  const plotWidth = Math.max(1, right - left);
  const y = (v: number) => bottom - ((clamp(v, axis) - axis.min) / (axis.max - axis.min)) * plotHeight;
  const y2 = (v: number) =>
    secondAxis ? bottom - ((clamp(v, secondAxis) - secondAxis.min) / (secondAxis.max - secondAxis.min)) * plotHeight : y(v);
  tickLabels.forEach((text, i) => {
    const py = y(axis.min + i * axis.step);
    if (primaryAxis?.gridlines ?? true) add("line", { x1: left, y1: py, x2: right, y2: py, stroke: gridColor, "stroke-width": gridWidth });
    if (!primaryAxis?.hidden) label(tickRight, py + LAYOUT.tickBaseline * textSize, text, "end");
  });
  if (!secondAxisOptions?.hidden)
    secondLabels.forEach((text, i) => {
      label(right + LAYOUT.tickGap, y2(secondAxis!.min + i * secondAxis!.step) + LAYOUT.tickBaseline * textSize, text, "start");
    });
  if (secondTitleBand) verticalLabel(frameRight - LAYOUT.tickLabelLeft - textSize * 0.3, (top + bottom) / 2, secondAxisOptions!.title!);
  // 分類の軸の線は値0の位置（書き出しの crosses="autoZero"）。目盛り線と同じく系列の下に描く。
  add("line", { x1: left, y1: y(0), x2: right, y2: y(0), stroke: gridColor, "stroke-width": gridWidth });
  const category = plotWidth / chart.categories.length;
  const step = labelStep(chart.categories.length, category, widest(chart.categories) + textSize);
  chart.categories.forEach((name, i) => {
    if (categoryAxis?.gridlines) {
      const at = left + category * i;
      add("line", { x1: at, y1: top, x2: at, y2: bottom, stroke: gridColor, "stroke-width": gridWidth });
    }
    // PowerPoint draws the names over the series, which reach them where values are negative.
    if (!categoryAxis?.hidden && i % step === 0)
      later(() => label(left + category * (i + 0.5), y(0) + LAYOUT.categoryBaseline[script], name));
  });
  later(() => axisTitles(top, bottom, left, right));
  const cx = (i: number) => left + category * (i + 0.5);
  // 面を最も奥、棒、折れ線の順に描く（PowerPointの複合グラフと同じ重なり）。
  for (const [index, group] of groups.entries()) {
    const yy = index ? y2 : y;
    for (const series of group.series.filter((s) => seriesKind(s) === "area")) {
      const range = group.ranges.get(series)!;
      part = seriesPart(chart.series.indexOf(series));
      const top_ = range.high.map((v, i) => `${round(cx(i))},${round(yy(v!))}`);
      const bottom_ = range.low.map((v, i) => `${round(cx(i))},${round(yy(v))}`).reverse();
      add("polygon", { points: [...top_, ...bottom_].join(" "), fill: cssColor(series.color, theme) });
      if (chartSeriesLabels(chart, series))
        for (const [i, value] of series.values.entries()) {
          if (value === null) continue;
          const middle = (yy(range.low[i]!) + yy(range.high[i]!)) / 2 + LAYOUT.tickBaseline * textSize;
          const text = chartLabelText(chart, value, i, undefined, series);
          // 両端の点は面の端にあるので、白い文字が面の外へ出ないよう内側へ寄せる。
          const first = i === 0,
            last = i === series.values.length - 1;
          const x = cx(i) + (first ? LAYOUT.labelGap : last ? -LAYOUT.labelGap : 0);
          later(() => dataLabel(series, x, middle, text, first ? "start" : last ? "end" : "middle", textSize, insideColor));
        }
    }
  }
  const gap = CHART_STYLE.gapWidth / 100;
  for (const [index, group] of groups.entries()) {
    const yy = index ? y2 : y;
    const bars = group.series.filter((s) => seriesKind(s) === "bar");
    // 集合縦棒: 棒の幅 = 分類の幅 / (系列の数 + 間隔)。間隔は棒の幅に対する割合（gapWidth）。積み上げは1本に重ねる。
    const slots = stackedKind === "bar" ? 1 : bars.length;
    const bar = category / (slots + gap);
    bars.forEach((series, si) => {
      const fill = cssColor(series.color, theme);
      const range = group.ranges.get(series)!;
      part = seriesPart(chart.series.indexOf(series));
      series.values.forEach((value, i) => {
        if (value === null) return;
        const a = yy(range.low[i]!),
          b = yy(range.high[i]!);
        const barLeft = left + category * i + (bar * gap) / 2 + (stackedKind === "bar" ? 0 : si) * bar;
        add("rect", { x: barLeft, y: Math.min(a, b), width: bar, height: Math.abs(b - a), fill });
        if (chartSeriesLabels(chart, series))
          barLabel(a, b, barLeft + bar / 2, chartLabelText(chart, value, i, undefined, series), false, series);
      });
    });
  }
  for (const [index, group] of groups.entries()) {
    const yy = index ? y2 : y;
    for (const series of group.series.filter((s) => seriesKind(s) === "line")) {
      const stroke = cssColor(series.color, theme);
      const range = group.ranges.get(series)!;
      part = seriesPart(chart.series.indexOf(series));
      for (const run of runs(range.high.map((v, i) => (v === null ? null : `${round(cx(i))},${round(yy(v))}`))))
        add("polyline", {
          points: run.join(" "),
          fill: "none",
          stroke,
          "stroke-width": lineWidth,
          "stroke-linejoin": "round",
          "stroke-linecap": "round",
        });
      range.high.forEach((v, i) => {
        if (v === null) return;
        add("circle", { cx: cx(i), cy: yy(v), r: radius, fill: stroke });
        if (chartSeriesLabels(chart, series))
          pointLabel(cx(i), yy(v), chartLabelText(chart, series.values[i]!, i, undefined, series), "line", series);
      });
    }
  }
  part = undefined;
  flushLabels();
  return svg;
}

type Axis = { min: number; max: number; step: number };

/**
 * The smallest distance between two labels under a bubble chart: twice the width of a label with one decimal, and one character.
 * An approximation that was not compared with PowerPoint.
 */
function horizontalSpacing(values: number[], textSize: number): number {
  const widest = Math.max(
    ...[Math.min(0, lowest(values)), Math.max(0, highest(values))].map((v) => textWidth(`${Math.trunc(v)}.0`, textSize)),
  );
  return Math.max(LAYOUT.minTickSpacing * textSize, widest * 2 + textSize);
}

/** The smallest distance between two labels under horizontal bars. PowerPoint keeps the same one for labels 6 to 24 pt wide. */
function barSpacing(values: number[], textSize: number): number {
  const widest = Math.max(...[lowest(values), highest(values)].map((v) => textWidth(String(Math.trunc(v)), textSize)));
  return Math.max(LAYOUT.horizontalTickSpacing * textSize, widest + textSize);
}

/** 最後の目盛りの数字が枠からはみ出さないよう、描画領域の右端を数字の幅の半分だけ内側にする。 */
function fitRight(right: number, width: number, lastLabel: string, textSize: number): number {
  return Math.min(right, width - LAYOUT.padding - textWidth(lastLabel, textSize) / 2);
}

/** 100%積み上げの値の軸。範囲は0〜100%（負の値があれば−100%から）に固定し、刻みだけを選ぶ。 */
function percentAxis(values: number[], length: number, textSize: number, horizontal = false): Axis {
  const min = Math.min(0, lowest(values)) < 0 ? -1 : 0;
  const spacing = horizontal
    ? Math.max(LAYOUT.minTickSpacing * textSize, textWidth("100%", textSize) + textSize)
    : LAYOUT.minTickSpacing * textSize;
  // 同じ軸に通常系列があれば、その値も含めて範囲を広げる。
  if (values.some((v) => Math.abs(v) > 1))
    return horizontal ? horizontalValueAxis(values, length, barSpacing(values, textSize)) : valueAxis(values, length, textSize);
  for (const step of [0.01, 0.02, 0.05, 0.1, 0.2, 0.25, 0.5, 1])
    if (length / Math.round((1 - min) / step) >= spacing) return { min, max: 1, step };
  return { min, max: 1, step: 1 - min };
}

interface RadarContext {
  /** Says which series the shapes to come stand for. */
  mark: (series?: number) => void;
  dataLabel: (series: ChartData["series"][number], x: number, y: number, text: string) => void;
  svg: SVGSVGElement;
  add: (tag: string, attrs: Record<string, string | number>, text?: string) => void;
  label: (x: number, y: number, text: string, anchor?: string, size?: number) => void;
  theme: Theme;
  textSize: number;
  gridColor: string;
  gridWidth: number;
  top: number;
  left: number;
  right: number;
  bottom: number;
}

/** レーダー: 12時の位置から時計回りに分類を置き、値の目盛りを多角形の目盛り線で描く。 */
function renderRadar(chart: ChartData, ctx: RadarContext): SVGSVGElement {
  const { svg, add, label, theme, textSize, gridColor, gridWidth, top, left, right, bottom } = ctx;
  const valueOptions = chart.valueAxis;
  // 分類の文字を外側に置く余白。
  const margin = textSize * 1.6 + Math.max(...chart.categories.map((c) => textWidth(c, textSize))) / 2;
  const cx = (left + right) / 2,
    cy = (top + bottom) / 2;
  const r = Math.max(1, Math.min((right - left) / 2 - margin, (bottom - top) / 2 - textSize * 1.6));
  // 半径は縦の値の軸より短いので、目盛りの間隔の下限を縮める（PowerPointとは比べていない近似）。
  const spacing = LAYOUT.minTickSpacing * textSize * 0.6;
  const axis = fixedAxis(spacedAxis(numbers(chart.series.flatMap((s) => s.values)), r, spacing, LAYOUT.headroom), valueOptions, r, spacing);
  const n = chart.categories.length;
  const angle = (i: number) => -Math.PI / 2 + (Math.PI * 2 * i) / n;
  const at = (v: number, i: number) => {
    const d = ((Math.min(Math.max(v, axis.min), axis.max) - axis.min) / (axis.max - axis.min)) * r;
    return [cx + d * Math.cos(angle(i)), cy + d * Math.sin(angle(i))] as const;
  };
  const ticks = Math.floor((axis.max - axis.min) / axis.step + 1e-9);
  for (let t = 0; t <= ticks; t++) {
    const v = axis.min + t * axis.step;
    if (valueOptions?.gridlines ?? true)
      add("polygon", {
        points: chart.categories.map((_, i) => at(v, i).map(round).join(",")).join(" "),
        fill: "none",
        stroke: gridColor,
        "stroke-width": gridWidth,
      });
    const text = valueOptions?.numberFormat ? formatChartNumber(v, valueOptions.numberFormat) : axisLabel(v, axis.step);
    if (!valueOptions?.hidden) label(cx - textSize * 0.4, at(v, 0)[1] + LAYOUT.tickBaseline * textSize, text, "end");
  }
  const step = labelStep(n, (Math.PI * 2 * r) / n, textSize);
  chart.categories.forEach((name, i) => {
    const [x1, y1] = at(axis.max, i);
    add("line", { x1: cx, y1: cy, x2: x1, y2: y1, stroke: gridColor, "stroke-width": gridWidth });
    if (i % step) return;
    const cos = Math.cos(angle(i)),
      sin = Math.sin(angle(i));
    const anchor = Math.abs(cos) < 0.1 ? "middle" : cos > 0 ? "start" : "end";
    // 上の分類は目盛りの数字と重ならないよう、頂点から文字1つ分離す。
    const gap = textSize * (sin < -0.1 ? 0.9 : 0.6);
    label(cx + (r + gap) * cos, cy + (r + gap) * sin + (sin > 0.1 ? textSize : sin < -0.1 ? 0 : textSize * 0.36), name, anchor);
  });
  const lineWidth = CHART_STYLE.lineWidth / EMU_PER_POINT;
  for (const [si, series] of chart.series.entries()) {
    ctx.mark(si);
    const color = cssColor(series.color, theme);
    const points = series.values.map((v, i) => (v === null ? null : at(v, i).map(round).join(",")));
    const line = { fill: "none", stroke: color, "stroke-width": lineWidth, "stroke-linejoin": "round" };
    if (chart.radarStyle === "filled")
      add("polygon", {
        points: series.values
          .map((v, i) =>
            at(v ?? 0, i)
              .map(round)
              .join(","),
          )
          .join(" "),
        fill: color,
      });
    else {
      const gap = points.indexOf(null);
      if (gap < 0) add("polygon", { points: points.join(" "), ...line });
      // The line goes around from the first empty cell, so that it also joins the last category to the first.
      else for (const run of runs([...points.slice(gap), ...points.slice(0, gap)])) add("polyline", { points: run.join(" "), ...line });
      if (chart.radarStyle !== "standard")
        series.values.forEach((v, i) => {
          if (v === null) return;
          const [x, y] = at(v, i);
          add("circle", { cx: x, cy: y, r: CHART_STYLE.markerSize / 2, fill: color });
        });
    }
  }
  ctx.mark();
  for (const series of chart.series)
    if (chartSeriesLabels(chart, series))
      series.values.forEach((v, i) => {
        if (v === null) return;
        const [x, y] = at(v, i);
        const offset = LAYOUT.labelGap + CHART_STYLE.markerSize;
        ctx.dataLabel(
          series,
          x + offset * Math.cos(angle(i)),
          y + offset * Math.sin(angle(i)) + LAYOUT.tickBaseline * textSize,
          chartLabelText(chart, v, i, undefined, series),
        );
      });
  return svg;
}

const chartRenderer: CustomRenderer<ChartData> = {
  id: CHART_ID,
  version: CHART_DATA_VERSION,
  create(element, context) {
    const host = context.document.createElement("div");
    Object.assign(host.style, { width: "100%", height: "100%" });
    const update: CustomRenderInstance<ChartData>["update"] = (next, ctx) => {
      if (!isChartElement(next)) throw new OperationError("extension-data", "Invalid chart data.");
      host.replaceChildren(renderChart(next, ctx.document, ctx.theme));
    };
    update(element, context);
    return { element: host, update, dispose: () => host.remove() };
  },
};
/** The chart extension for createRenderSdk: chartExtension with the renderer of charts. */
export const chartRenderExtension = {
  ...chartExtension,
  renderers: new CustomRendererRegistry([chartRenderer]),
} satisfies RenderExtension;
