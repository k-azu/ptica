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
  /** The baseline of the title, and the top of the plot below it, with a title of 18.62 pt. Japanese lines are higher. */
  titleBaseline: { eastAsian: 29.5, latin: 25.1 },
  titlePlotTop: { eastAsian: 51, latin: 42.5 },
  /** 凡例のベースラインの、枠の下端からの位置（下の凡例）。 */
  legendBaseline: 12.4,
  /** The middle of the keys of a legend above the baseline of its names, as a multiple of the text size. */
  legendKeyCenter: 0.325,
  /** The middle of a row of entries, right of the middle of the chart. */
  legendRowCenter: 2,
  /** A legend above the plot: its baseline below the top, and the band that it takes. A legend below a pie or radar takes the same. */
  topLegendBaseline: 8.9,
  legendBand: 26.7,
  /** More rows of a legend: their distance, and by how much two rows take less than two distances more than the band of one row. */
  legendRow: 20.47,
  legendRowOverlap: 1.55,
  /** The space between entries whose key is a line, more than between others. */
  legendLineGap: 0.7,
  /** The share of the width that a row of entries can take, and the space between its entries at least, or between columns of more rows. */
  legendRowShare: 0.875,
  legendColumnGap: 3.5,
  /**
   * 分類の文字のベースラインの、分類の軸の線からの下がりと、その下の凡例のベースラインまで。
   * 和文を含む分類は行が高い。値に負があると軸の線は描画領域の中にあり、文字は線のすぐ下に重ねて帯を取らない。
   */
  categoryBaseline: { eastAsian: 23.2, latin: 20.4 },
  categoryToLegend: { eastAsian: 26.1, latin: 23.5 },
  /** 分類の帯がないとき、描画領域の下端から凡例のベースラインまで。 */
  plotToLegend: 27.5,
  /** The same for the hidden value axis of horizontal bars. */
  barsToLegend: 26.3,
  /**
   * The height of a chart for each label of a vertical value axis, as a multiple of the text size, and the height that does not
   * count: always, and with a legend above or below the plot or a title of the horizontal axis. A title of the chart counts fully.
   */
  tickLabelHeight: 1.22,
  verticalReserve: 36.6,
  legendReserve: 26.5,
  axisTitleReserve: { eastAsian: 22, latin: 17 },
  /**
   * The width of a chart for each step of a horizontal value axis, and the width that does not count, as multiples of the text size.
   */
  horizontalStep: 3.74,
  horizontalReserve: 1.97,
  /** The radius that a radar needs for each step of its axis after the first one, as a multiple of the text size. */
  radarStep: 1.32,
  /** The margin on each side of zero that has values, as a share of the range from the lowest to the highest value and zero. */
  headroom: 0.05,
  /** A legend at the side: the distance of its rows, and how far their middle lies below the middle of the chart. */
  sideLegendCenter: 3.55,
  /** By how much a legend at the side may reach above the plot below a title. */
  sideLegendTitle: 8.5,
  /** An entry at the side that takes more than the first share of the width is wrapped to the second one. */
  sideLegendShare: 0.324,
  sideLegendWrapped: 0.2965,
  /** The lines of a wrapped name, and by how much each of them makes all entries higher. */
  wrappedLine: { eastAsian: 19.9, latin: 15.1 },
  wrappedEntry: 14.45,
  /** The estimate of the width of a name may exceed its line by this much. */
  wrappedSlack: 2,
  /** The names in a legend at the right end this far from the edge of the chart. */
  sideLegendRight: 10,
  /** Between a legend at the left and the numbers of the axis. */
  sideLegendToTicks: 3.95,
  /** The bottom of a chart without a legend, below the frame, where the baseline of a legend would have to be. */
  noLegendBaseline: -13.85,
  /** The band of an axis title, and the baseline of the title in it, seen from the side of the frame. Japanese lines are higher. */
  axisTitleBand: { eastAsian: 29.1, latin: 23.7 },
  axisTitleLeft: { eastAsian: 26.8, latin: 24.1 },
  axisTitleRight: { eastAsian: 18.3, latin: 15.6 },
  axisTitleBottom: { eastAsian: 32.3, latin: 29.7 },
  axisTitleTop: { eastAsian: 15.9, latin: 13.2 },
  /** The middle of the title of a vertical axis, below the middle of the plot. */
  axisTitleShift: 1.2,
  /** The band of an axis above the plot, and the baseline of its numbers above the plot. */
  upperAxisBand: 17.9,
  upperAxisBaseline: 12.3,
  /** The middle of a data label from its point, above or below it, and the side of a label beside a point. */
  pointLabelMiddle: 14.3,
  pointLabelSide: 8.5,
  /** The middle of a data label from the end of a column, and the side of a label from the end of a horizontal bar. */
  columnLabelMiddle: 11.8,
  barLabelSide: 6,
  /** The baseline of a data label below its middle, as a multiple of the text size, and the same in pies and radars. */
  labelBaseline: 0.47,
  roundLabelBaseline: 0.35,
  /** The share of its radius that a pie keeps with labels outside it, and a doughnut with any labels, and what it loses besides. */
  pieLabelShare: 0.875,
  pieLabelBand: 1.5,
  /** Half the height of a label of a pie, and the space on each side of its text. */
  pieLabelHalfHeight: 8.6,
  pieLabelSide: 3.2,
  /** How close the labels of a pie come to the edge of the chart. */
  pieLabelEdge: 2.9,
  /** The labels around a pie or radar start at a circle that is larger by this factor, and those at its inner edge at a smaller one. */
  outerLabelCircle: 1.045,
  innerLabelCircle: 0.963,
  /** The radius that a radar loses to the name above it, and the space beside its other names. */
  radarTop: { eastAsian: 18.8, latin: 13.4 },
  radarSide: 1.1,
  /** The names of a radar stand at a circle larger by this factor. Their baselines, seen from there: above, below and beside the radar. */
  radarNameCircle: 1.04,
  radarNameAbove: { eastAsian: -7.2, latin: -4.4 },
  radarNameBelow: { eastAsian: 14.2, latin: 11.4 },
  radarNameBeside: 3.5,
  /** The names beside a radar make it smaller only up to this share of the width. */
  radarNameShare: 0.2,
  /** The right side of the numbers of a radar from its axis. */
  radarTicks: 12.1,
  /** The middle of a data label from its point, as a share of the radius. */
  radarLabelMiddle: 0.2,
} as const;

/**
 * The keys of a legend: their size, the gap to the name, the place in a legend at the left, and the space between a legend at the
 * side and a pie or plot. If the legend has a line with its marker, all keys are as wide as that line.
 */
export const LEGEND_KEYS = {
  square: { width: 6.6, height: 6.6, gap: 3, left: 11.3, side: 16.5 },
  line: { width: 19.2, height: 6.6, gap: 2.1, left: 10.45, side: 16 },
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

/** The classes of characters that are about as wide, in em. The first class that has a character counts. */
const CHARACTER_WIDTHS: readonly (readonly [RegExp, number])[] = [
  [/[\u2e80-\u{10ffff}]/u, 1],
  [/[ .,:;'|!ijlI]/, 0.24],
  [/[-()/frtJ]/, 0.32],
  [/[ckstvxyzELFS]/, 0.44],
  [/[mwMW%@&]/, 0.8],
  [/[DGHNOQU]/, 0.64],
  [/[ABCRVX]/, 0.55],
];
/** An estimate of the width of a text (pt), because nothing can be measured before it is drawn. */
function textWidth(text: string, size: number): number {
  let em = 0;
  for (const char of text) em += CHARACTER_WIDTHS.find(([characters]) => characters.test(char))?.[1] ?? 0.507;
  return em * size;
}
const scriptOf = (texts: readonly string[]) => (texts.some((text) => /[\u2e80-\u{10ffff}]/u.test(text)) ? "eastAsian" : "latin");

type AxisOptions = ChartData["valueAxis"];
interface Range {
  lo: number;
  hi: number;
}

/**
 * The range of the values, down or up to zero. Values that lie within a sixth of the one farthest from zero stand apart from it,
 * and their axis starts near them.
 */
function valueRange(values: number[]): Range & { apart: boolean } {
  const lo = lowest(values),
    hi = highest(values);
  const spread = hi - lo;
  const apart = spread > 0 && (lo > 0 || hi < 0) && spread < Math.max(hi, -lo) / 6;
  return apart ? { lo, hi, apart } : { lo: Math.min(0, lo), hi: Math.max(0, hi), apart };
}

/** Puts the ends that the document sets in the place of the automatic ones, and a margin beyond the others that are not zero. */
function axisRange({ lo, hi }: Range, options: AxisOptions, headroom: number): Range {
  const min = options?.min,
    max = options?.max;
  // An axis without values between a set end and zero is as long as that end is far from zero.
  const length = (end: number) => Math.abs(end) || 1;
  if (min !== undefined && max !== undefined) return { lo: min, hi: max };
  if (min !== undefined && hi <= min) return { lo: min, hi: min + length(min) };
  if (max !== undefined && lo >= max) return { lo: max - length(max), hi: max };
  if (lo === hi) return { lo, hi: lo + 1 };
  const low = min ?? lo,
    high = max ?? hi;
  const margin = (high - low) * headroom;
  return { lo: min ?? (lo < 0 ? lo - margin : lo), hi: max ?? (hi > 0 ? hi + margin : hi) };
}

/** The range of columns, bars, lines, areas and radars. Where the values stand apart from zero, it starts half their spread before them. */
function plainRange(values: number[], options: AxisOptions, headroom: number): Range {
  const { lo, hi, apart } = valueRange(values);
  const lead = apart ? (hi - lo) / 2 : 0;
  return axisRange({ lo: lo > 0 ? lo - lead : lo, hi: hi < 0 ? hi + lead : hi }, options, headroom);
}

/** The range of the points of a scatter chart. It gets the same margin on both sides where the values stand apart from zero. */
function scatterRange(values: number[], options: AxisOptions): Range {
  const { lo, hi, apart } = valueRange(values);
  const lead = apart ? (hi - lo) * LAYOUT.headroom : 0;
  return axisRange({ lo: lo > 0 ? lo - lead : lo, hi: hi < 0 ? hi + lead : hi }, options, LAYOUT.headroom);
}

/** The range that holds the largest bubble around each point, but crosses zero only where a bubble does. */
function bubbleRange(values: number[], options: AxisOptions, bubbleScale: number): Range {
  const { lo, hi, apart } = valueRange(values);
  const padding = ((hi - lo) * bubbleScale) / 6;
  const low = lowest(values) - padding,
    high = highest(values) + padding;
  return axisRange(apart ? { lo: low, hi: high } : { lo: Math.min(0, low), hi: Math.max(0, high) }, options, 0);
}

/** PowerPoint divides the range of an automatic axis, with its margins, into at most this many steps. */
const MAX_AUTOMATIC_STEPS = 10;
/** 描画資源の上限。PowerPointの目盛り間隔を近似する値ではない。 */
const MAX_AXIS_TICKS = 1000;

/**
 * The axis for a range: the finest step of 1, 2 or 5 times a power of ten whose labels fit, or the one that the document sets.
 * Measured in PowerPoint 16.0 on about 750 charts of all kinds, from 65 to 650 pt wide and high. The ends that the document does
 * not set move out to a whole number of steps, counted from the set end, or from zero if there is none.
 */
function axisFor({ lo, hi }: Range, options: AxisOptions, fits: (steps: number) => boolean): Axis {
  const min = options?.min,
    max = options?.max,
    span = hi - lo;
  const stepsOf = (step: number) => Math.max(1, Math.ceil(span / step - 1e-9));
  const place = (step: number): Axis => {
    if (min !== undefined && max !== undefined) return { min, max, step };
    if (min !== undefined) return { min, max: min + stepsOf(step) * step, step };
    if (max !== undefined) return { min: max - stepsOf(step) * step, max, step };
    // A value that is a multiple itself must not gain a step from rounding, and -0 becomes 0.
    return { min: Math.floor(lo / step + 1e-9) * step + 0, max: Math.ceil(hi / step - 1e-9) * step + 0, step };
  };
  if (options?.majorUnit !== undefined) {
    // 文書の刻みは保持し、過密な目盛りだけを間引く。極小値で除算がInfinityになっても配列やループを膨らませない。
    const intervals = span / options.majorUnit;
    if (intervals <= MAX_AXIS_TICKS - 1) return place(options.majorUnit);
    const multiple = Math.ceil(intervals / (MAX_AXIS_TICKS - 1));
    return place(Number.isFinite(multiple) ? options.majorUnit * multiple : span / (MAX_AXIS_TICKS - 1));
  }
  let exponent = Math.floor(Math.log10(span)) - 1;
  for (let i = 0; i < 40; i++, exponent++)
    for (const unit of [1, 2, 5]) {
      const step = unit * 10 ** exponent;
      if (span / step > MAX_AUTOMATIC_STEPS + 1e-9) continue;
      // One step remains even where its labels do not fit.
      if (stepsOf(step) === 1 || fits(stepsOf(step))) return place(step);
    }
  return { min: lo, max: hi, step: span };
}

/** Whether the labels of a vertical axis fit above each other in the height that the chart leaves for them. */
const fitsHeight = (height: number, textSize: number) => (steps: number) => (steps + 1) * LAYOUT.tickLabelHeight * textSize <= height;
/** The vertical axis of columns, lines and areas. The height is that of the chart without the reserves in LAYOUT. */
export const valueAxis = (values: number[], height: number, textSize: number, options?: AxisOptions, headroom: number = LAYOUT.headroom) =>
  axisFor(plainRange(values, options, headroom), options, fitsHeight(height, textSize));

/** Whether the labels fit below a chart of this width without a side legend and an axis title. Their own width does not count. */
const fitsWidth = (width: number, textSize: number) => (steps: number) =>
  (LAYOUT.horizontalReserve + steps * LAYOUT.horizontalStep) * textSize <= width;

/** 目盛りの文字。小数の桁数は刻みから決め、末尾の0を落とす（0.5刻みなら 0、0.5、1、1.5）。 */
export function axisLabel(value: number, step: number, start = 0): string {
  // An axis that starts between two multiples of the step needs the decimals of its start.
  const decimals = Math.max(
    ...[step, start].map((n) => {
      let digits = 0;
      while (digits < 10 && Math.abs(Number(n.toFixed(digits)) - n) > step * 1e-6) digits++;
      return digits;
    }),
  );
  const text = value.toFixed(decimals);
  const trimmed = text.includes(".") ? text.replace(/\.?0+$/, "") : text;
  return trimmed === "-0" ? "0" : trimmed;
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
      const { width, gap } = keyOf(entry);
      legendEntry(start - width - gap, y, entry);
      for (const node of [...svg.children].slice(count)) node.setAttribute("data-label-key", series.name);
    }
  };
  const pointLabel = (x: number, y: number, text: string, kind: ChartData["kind"], series: ChartData["series"][number]) => {
    const position = chartLabelPosition(chart, kind, series);
    const baseline = y + LAYOUT.labelBaseline * textSize;
    later(() => {
      if (position === "above") dataLabel(series, x, baseline - LAYOUT.pointLabelMiddle, text);
      else if (position === "below") dataLabel(series, x, baseline + LAYOUT.pointLabelMiddle, text);
      else if (position === "left") dataLabel(series, x - LAYOUT.pointLabelSide, baseline, text, "end");
      else if (position === "center") dataLabel(series, x, baseline, text);
      else dataLabel(series, x + LAYOUT.pointLabelSide, baseline, text, "start");
    });
  };
  /** The label of a bar. The start and the end lie along the value, and cross is the middle of the bar across it. */
  const barLabel = (start: number, end: number, cross: number, text: string, sideways: boolean, series: ChartData["series"][number]) => {
    const position = chartLabelPosition(chart, "bar", series);
    const fill = chartLabelInside("bar", position) ? insideColor : textColor;
    const direction = end === start ? (sideways ? 1 : -1) : Math.sign(end - start);
    later(() => {
      if (sideways) {
        const baseline = cross + LAYOUT.labelBaseline * textSize;
        const outward = direction > 0 ? "start" : "end",
          inward = direction > 0 ? "end" : "start";
        if (position === "outsideEnd") dataLabel(series, end + direction * LAYOUT.barLabelSide, baseline, text, outward, textSize, fill);
        else if (position === "insideEnd") dataLabel(series, end - direction * LAYOUT.barLabelSide, baseline, text, inward, textSize, fill);
        else if (position === "insideBase")
          dataLabel(series, start + direction * LAYOUT.barLabelSide, baseline, text, outward, textSize, fill);
        else dataLabel(series, (start + end) / 2, baseline, text, "middle", textSize, fill);
        return;
      }
      const half = LAYOUT.columnLabelMiddle;
      const center =
        position === "outsideEnd"
          ? end + direction * half
          : position === "insideEnd"
            ? end - direction * half
            : position === "insideBase"
              ? start + direction * half
              : (start + end) / 2;
      dataLabel(series, cross, center + LAYOUT.labelBaseline * textSize, text, "middle", textSize, fill);
    });
  };
  const flushLabels = () => {
    for (const draw of pendingLabels) draw();
  };

  let top: number = LAYOUT.padding;
  if (chart.title) {
    const script = scriptOf([chart.title]),
      scale = titleSize / 18.62;
    label(width / 2, LAYOUT.titleBaseline[script] * scale, chart.title, "middle", titleSize);
    top = LAYOUT.titlePlotTop[script] * scale;
  }
  const circularChart = isCircularChart(chart.kind);
  /** The top of the chart below its title. */
  const plotTop = top;
  const legend = chart.legend ?? (circularChart ? "right" : "bottom");
  let right = width - LAYOUT.padding;
  /** The right side of a legend at the left. */
  let edge = 0;
  const pointColor = (i: number) => cssColor(chartPointColor(chart.series[0]!, i), theme);
  const circular = circularChart;
  const seriesKind = (s: ChartData["series"][number]) => chartSeriesKind(chart, s);
  type Entry = { name: string; color: string; line: boolean; marker?: boolean; part?: string };
  const entries: Entry[] = circular
    ? chart.categories.map((name, i) => ({ name, color: pointColor(i), line: false, part: pointPart(i) }))
    : legendSeries(chart, legend === "left" || legend === "right").map((s) => {
        const k = seriesKind(s);
        // The key of a series that is drawn as a line is a line with its marker, and that of any other a square.
        const line = k === "line" || (k === "radar" && chart.radarStyle !== "filled") || (k === "scatter" && !!chart.scatterLines);
        const marker = k !== "radar" || chart.radarStyle !== "standard";
        return { name: s.name, color: cssColor(s.color, theme), line, marker, part: seriesPart(chart.series.indexOf(s)) };
      });
  const keyOf = (entry: Entry) => LEGEND_KEYS[entry.line ? "line" : "square"];
  const legendKey = LEGEND_KEYS[entries.some((entry) => entry.line) ? "line" : "square"];
  const entryWidth = (entry: Entry) => legendKey.width + legendKey.gap + textWidth(entry.name, textSize);
  const legendEntry = (x: number, baseline: number, entry: Entry, key: (typeof LEGEND_KEYS)["line" | "square"] = keyOf(entry)) => {
    const center = baseline - LAYOUT.legendKeyCenter * textSize;
    if (entry.line) {
      add("line", {
        x1: x,
        y1: center,
        x2: x + key.width,
        y2: center,
        stroke: entry.color,
        "stroke-width": CHART_STYLE.lineWidth / EMU_PER_POINT,
        "stroke-linecap": "round",
      });
      if (entry.marker !== false) add("circle", { cx: x + key.width / 2, cy: center, r: CHART_STYLE.markerSize / 2, fill: entry.color });
    } else if (chart.kind === "scatter" || chart.kind === "bubble")
      add("circle", { cx: x + key.width / 2, cy: center, r: CHART_STYLE.markerSize / 2, fill: entry.color });
    else add("rect", { x, y: center - key.height / 2, width: key.width, height: key.height, fill: entry.color });
    if (entry.name) label(x + key.width + key.gap, baseline, entry.name, "start");
  };

  // Entries that do not fit in one row stand in columns of the same width, in as few rows as possible.
  const widths = entries.map(entryWidth);
  const sum = widths.reduce((total, w) => total + w, 0),
    columnWidth = Math.max(...widths) + LAYOUT.legendColumnGap,
    rowWidth = width * LAYOUT.legendRowShare;
  const oneRow = sum + (entries.length - 1) * LAYOUT.legendColumnGap <= rowWidth;
  const inRow = oneRow ? entries.length : Math.max(1, Math.floor((rowWidth + LAYOUT.legendColumnGap) / columnWidth));
  const rows = Math.ceil(entries.length / inRow);
  const columns = Math.ceil(entries.length / rows);
  const legendBand = LAYOUT.legendBand + (rows > 1 ? (rows - 1) * LAYOUT.legendRow - LAYOUT.legendRowOverlap : 0);
  /** Draws a legend above or below the plot, from the baseline of its first row. */
  const legendRows = (baseline: number) => {
    const natural =
      legendGap(entries.map((entry) => textWidth(entry.name, textSize))) + (legendKey === LEGEND_KEYS.line ? LAYOUT.legendLineGap : 0);
    const gap = Math.min(natural, (rowWidth - sum) / Math.max(1, entries.length - 1));
    const total = oneRow ? sum + gap * (entries.length - 1) : columns * columnWidth - LAYOUT.legendColumnGap;
    const start = width / 2 + LAYOUT.legendRowCenter - total / 2;
    let x = start;
    for (const [i, entry] of entries.entries()) {
      if (i && i % columns === 0) x = start;
      part = entry.part;
      legendEntry(x, baseline + Math.floor(i / columns) * LAYOUT.legendRow, entry, legendKey);
      x += oneRow ? widths[i]! + gap : columnWidth;
    }
    part = undefined;
  };
  /** A legend at the side lists its entries from top to bottom and takes a band beside the plot. PowerPoint leaves out those that do not fit. */
  const legendColumn = (side: "left" | "right") => {
    const keyAdvance = legendKey.width + legendKey.gap;
    const wrapped = Math.max(...widths) > width * LAYOUT.sideLegendShare;
    const legendWidth = wrapped ? width * LAYOUT.sideLegendWrapped : Math.max(...widths);
    const names = entries.map((entry) =>
      wrapped ? wrapName(entry.name, legendWidth - keyAdvance + LAYOUT.wrappedSlack, textSize) : [entry.name],
    );
    const rowHeight = LAYOUT.legendRow + LAYOUT.wrappedEntry * (Math.max(...names.map((lines) => lines.length)) - 1);
    const shown = Math.max(
      1,
      Math.min(entries.length, Math.floor((height - LAYOUT.padding - top + (chart.title ? LAYOUT.sideLegendTitle : 0)) / rowHeight)),
    );
    const legendLeft = side === "right" ? width - LAYOUT.sideLegendRight - legendWidth : legendKey.left;
    const first = (top + height - LAYOUT.padding) / 2 + LAYOUT.sideLegendCenter - (shown * rowHeight - LAYOUT.legendRow) / 2;
    for (const [i, entry] of entries.slice(0, shown).entries()) {
      part = entry.part;
      const baseline = first + i * rowHeight;
      const [line, ...rest] = names[i]!;
      legendEntry(legendLeft, baseline, { ...entry, name: line! }, legendKey);
      const lineHeight = LAYOUT.wrappedLine[/[a-z0-9]/i.test(entry.name) ? "latin" : "eastAsian"];
      for (const [n, text] of rest.entries()) label(legendLeft + keyAdvance, baseline + (n + 1) * lineHeight, text, "start");
    }
    part = undefined;
    if (side === "right") right = legendLeft - legendKey.side;
    else edge = legendLeft + legendWidth;
  };
  if (legend === "top") {
    legendRows(top + LAYOUT.topLegendBaseline);
    top += legendBand;
  }
  if (legend === "bottom") legendRows(height - LAYOUT.legendBaseline + LAYOUT.legendBand - legendBand);
  if (legend === "left" || legend === "right") legendColumn(legend);
  /** The room for a pie or radar, which has no axes beside or below it. */
  const roundLeft = edge ? edge + legendKey.side : LAYOUT.padding,
    roundBottom = height - LAYOUT.padding - (legend === "bottom" ? legendBand : 0);

  if (circular) {
    const pieSeries = chart.series[0]!;
    // A negative value has a slice of its size, as in PowerPoint, and an empty cell has none.
    const values = pieSeries.values.map((value) => Math.abs(value ?? 0)),
      total = values.reduce((a, b) => a + b, 0);
    const pieLabels = chartSeriesLabels(chart, pieSeries);
    const pieLabelPosition = chartLabelPosition(chart, chart.kind, pieSeries);
    const outside = !!pieLabels && pieLabelPosition === "outsideEnd";
    const labelTexts = pieSeries.values.map((value, i) => chartLabelText(chart, value ?? 0, i, total, pieSeries));
    const cx = (roundLeft + right) / 2,
      cy = (top + roundBottom) / 2,
      room = Math.max(0, Math.min(right - roundLeft, roundBottom - top) / 2);
    const labelsAround = outside || (pieLabels && chart.kind === "doughnut");
    const r = labelsAround ? Math.max(0, room * LAYOUT.pieLabelShare - LAYOUT.pieLabelBand) : room;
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
        const half = textWidth(labelTexts[i]!, textSize) / 2;
        const [dx, dy] =
          inner || pieLabelPosition === "center"
            ? [Math.cos(middle) * ((r + inner) / 2), Math.sin(middle) * ((r + inner) / 2)]
            : pieLabelOffset(middle, r, half, outside);
        const limit = width - LAYOUT.pieLabelEdge - half;
        const x = Math.max(width - limit, Math.min(limit, cx + dx)),
          y = cy + dy + LAYOUT.roundLabelBaseline * textSize;
        const fill = chartLabelInside(chart.kind, pieLabelPosition) ? insideColor : textColor;
        later(() => dataLabel(pieSeries, x, y, labelTexts[i]!, "middle", textSize, fill, pointColor(i)));
      }
      angle = end;
    });
    part = undefined;
    flushLabels();
    return svg;
  }

  const horizontalBars = chart.direction === "horizontal";
  const categoryAxis = chart.categoryAxis,
    primaryAxis = chart.valueAxis,
    secondAxisOptions = chart.secondaryValueAxis;
  const bottomTitle = horizontalBars ? primaryAxis?.title : categoryAxis?.title,
    leftTitle = horizontalBars ? categoryAxis?.title : primaryAxis?.title;
  const titleBand = (title: string | undefined) => (title ? LAYOUT.axisTitleBand[scriptOf([title])] : 0);
  // A chart without a legend below it ends as if the legend were below the frame.
  const frameBottom =
    legend === "bottom" ? height - LAYOUT.legendBaseline + LAYOUT.legendBand - legendBand : height - LAYOUT.noLegendBaseline;
  /** Where the baseline of the legend would be if the title of the axis below the plot did not lie between them. */
  const legendBaseline = frameBottom - titleBand(bottomTitle);
  const sideLegend = edge ? edge + LAYOUT.sideLegendToTicks : 0;
  /** The left end of the numbers or names of the vertical axis. Without them, the plot starts at the padding. */
  const labelsLeft = sideLegend + LAYOUT.tickLabelLeft + titleBand(leftTitle);
  const plotStart = labelsLeft - LAYOUT.tickLabelLeft + LAYOUT.padding;
  /** The right end of the chart without a legend at the right. */
  const frameRight = right + LAYOUT.padding;
  /** The height for the steps of a vertical value axis. The names of the categories count the same if they are Japanese, hidden or inside the plot. */
  const verticalSpace =
    height -
    LAYOUT.verticalReserve -
    (plotTop - LAYOUT.padding) -
    (legend === "top" || legend === "bottom" ? LAYOUT.legendReserve + legendBand - LAYOUT.legendBand : 0) -
    (bottomTitle ? LAYOUT.axisTitleReserve[scriptOf([bottomTitle])] : 0);
  /** The width for a horizontal value axis, before the names of the categories take their part. */
  const horizontalSpace = frameRight - sideLegend - titleBand(leftTitle);
  const axisTitles = (plotTop: number, plotBottom: number, plotLeft: number, plotRight: number) => {
    const middle = (plotTop + plotBottom) / 2 + LAYOUT.axisTitleShift;
    if (leftTitle) verticalLabel(sideLegend + LAYOUT.axisTitleLeft[scriptOf([leftTitle])], middle, leftTitle);
    if (bottomTitle) label((plotLeft + plotRight) / 2, frameBottom - LAYOUT.axisTitleBottom[scriptOf([bottomTitle])], bottomTitle);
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
      left: roundLeft,
      right,
      bottom: roundBottom,
    });
  const lineWidth = CHART_STYLE.lineWidth / EMU_PER_POINT,
    radius = CHART_STYLE.markerSize / 2;
  const tickLabelsOf = (axis: Axis, percent = false, format?: string) =>
    Array.from({ length: Math.floor((axis.max - axis.min) / axis.step + 1e-9) + 1 }, (_, i) =>
      format
        ? formatChartNumber(axis.min + i * axis.step, format)
        : percent
          ? `${axisLabel((axis.min + i * axis.step) * 100, axis.step * 100, axis.min * 100)}%`
          : axisLabel(axis.min + i * axis.step, axis.step, axis.min),
    );
  const clamp = (v: number, axis: Axis) => Math.min(Math.max(v, axis.min), axis.max);
  const widest = (labels: string[]) => Math.max(...labels.map((t) => textWidth(t, textSize)));
  const script = scriptOf(chart.categories);

  if (chart.kind === "scatter" || chart.kind === "bubble") {
    // 散布図: 下に数の軸（X）、左に値の軸（Y）。目盛り線はYだけ（書き出しと同じ）。
    const xsOf = (s: ChartData["series"][number]) => s.xValues ?? chart.xValues ?? chart.categories.map((_, i) => i + 1);
    const xs = numbers(chart.series.flatMap(xsOf));
    const ys = numbers(chart.series.flatMap((s) => s.values));
    const bubble = chart.kind === "bubble";
    const bubbleScale = (chart.bubbleScale ?? 100) / 100;
    const rangeOf = (values: number[], options: AxisOptions) =>
      bubble ? bubbleRange(values, options, bubbleScale) : scatterRange(values, options);
    const yRange = rangeOf(ys, primaryAxis);
    const yAxis = axisFor(yRange, primaryAxis, fitsHeight(verticalSpace, textSize));
    // The numbers of the horizontal axis take a band below the plot, unless they stand inside it.
    const bottom =
      yAxis.min < 0 || categoryAxis?.hidden
        ? legendBaseline - LAYOUT.plotToLegend
        : legendBaseline - LAYOUT.categoryToLegend.latin - LAYOUT.categoryBaseline.latin;
    const yLabels = tickLabelsOf(yAxis, false, primaryAxis?.numberFormat);
    let tickRight = labelsLeft + (primaryAxis?.hidden ? 0 : widest(yLabels));
    const plotHeight = Math.max(1, bottom - top);
    const xAxis = axisFor(rangeOf(xs, categoryAxis), categoryAxis, fitsWidth(horizontalSpace, textSize));
    const xLabels = tickLabelsOf(xAxis, false, categoryAxis?.numberFormat);
    right = fitRight(right, frameRight, xLabels.at(-1)!, textSize);
    const first = plotStart + textWidth(xLabels[0]!, textSize) / 2;
    let left = primaryAxis?.hidden ? first : Math.max(first, tickRight + LAYOUT.tickGap);
    if (xAxis.min < 0 && xAxis.max >= 0) {
      left = first;
      tickRight = left + (-xAxis.min / (xAxis.max - xAxis.min)) * (right - left) - LAYOUT.tickGap;
    }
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
    const values = numbers(series.flatMap((s) => ranges.get(s)!.high.filter((_, i) => s.values[i] !== null)));
    return { series, ranges, values, percent: percent && stacked.length > 0 };
  });
  const [primary, secondary] = groups as [(typeof groups)[0], (typeof groups)[0]];
  const horizontal = chart.direction === "horizontal";
  // PowerPoint draws all series on one scale if one of the two value axes is hidden, and takes the settings of the other one.
  const both = primary.series.length > 0 && secondary.series.length > 0;
  const shared = both && !!(primaryAxis?.hidden || secondAxisOptions?.hidden);
  const second = both ? secondary : undefined;
  const first = shared
    ? { ...primary, values: [...primary.values, ...secondary.values] }
    : both || primary.series.length
      ? primary
      : secondary;
  const firstOptions = shared && primaryAxis?.hidden && !secondAxisOptions?.hidden ? secondAxisOptions : primaryAxis;
  /** The axis of shares ends at the values themselves. */
  const headroomOf = (group: (typeof groups)[0]) => (group.percent ? 0 : LAYOUT.headroom);

  if (horizontal) {
    // 横棒: 分類を左に下から順に、値の軸を下に置く（PowerPointの横棒の既定の向き）。
    const bottom = primaryAxis?.hidden
      ? legendBaseline - LAYOUT.barsToLegend
      : legendBaseline - LAYOUT.categoryToLegend.latin - LAYOUT.categoryBaseline.latin;
    const categoryRight = labelsLeft + (categoryAxis?.hidden ? 0 : widest(chart.categories));
    const fits = fitsWidth(horizontalSpace, textSize);
    const axisOf = (group: (typeof groups)[0], options: AxisOptions) =>
      axisFor(plainRange(group.values, options, headroomOf(group)), options, fits);
    const axis = axisOf(first, firstOptions);
    const valueLabels = tickLabelsOf(axis, first.percent, primaryAxis?.numberFormat);
    right = fitRight(right, frameRight, valueLabels.at(-1)!, textSize);
    const firstLabel = plotStart + textWidth(valueLabels[0]!, textSize) / 2;
    let left = categoryAxis?.hidden ? firstLabel : Math.max(firstLabel, categoryRight + LAYOUT.tickGap);
    const secondAxis = shared ? axis : second && axisOf(second, secondAxisOptions);
    const secondLabels = secondAxis ? tickLabelsOf(secondAxis, secondary.percent, secondAxisOptions?.numberFormat) : [];
    if (secondAxis) {
      if (secondAxisOptions?.title) {
        const title = secondAxisOptions.title,
          baseline = top + LAYOUT.axisTitleTop[scriptOf([title])];
        later(() => label((left + right) / 2, baseline, title));
        top += titleBand(title);
      }
      if (!secondAxisOptions?.hidden) {
        right = fitRight(right, frameRight, secondLabels.at(-1)!, textSize);
        top += LAYOUT.upperAxisBand;
      }
    }
    const plotRight = right;
    if (axis.min < 0) {
      // The names stand left of zero inside the plot, so the plot only needs room for its first label, or for names that reach further.
      const zeroShare = Math.min(1, -axis.min / (axis.max - axis.min));
      left = zeroShare < 1 ? Math.max(firstLabel, (left - zeroShare * plotRight) / (1 - zeroShare)) : firstLabel;
    }
    const px = (v: number) => left + ((clamp(v, axis) - axis.min) / (axis.max - axis.min)) * (plotRight - left);
    const px2 = (v: number) =>
      secondAxis ? left + ((clamp(v, secondAxis) - secondAxis.min) / (secondAxis.max - secondAxis.min)) * (plotRight - left) : px(v);
    if (!secondAxisOptions?.hidden)
      secondLabels.forEach((text, i) => {
        label(px2(secondAxis!.min + i * secondAxis!.step), top - LAYOUT.upperAxisBaseline, text);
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
    if (categoryAxis?.gridlines)
      // The lines stand between the categories, and on both ends of the axis.
      for (let i = 0; i <= chart.categories.length; i++) {
        const at = bottom - category * i;
        add("line", { x1: left, y1: at, x2: right, y2: at, stroke: gridColor, "stroke-width": gridWidth });
      }
    chart.categories.forEach((name, i) => {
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

  const axisOf = (group: (typeof groups)[0], options: AxisOptions) =>
    valueAxis(group.values, verticalSpace, textSize, options, headroomOf(group));
  const axis = axisOf(first, firstOptions);
  // The names of the categories take a band below the plot, unless the axis goes below zero and they stand inside the plot.
  const bottom =
    axis.min < 0 || categoryAxis?.hidden
      ? legendBaseline - LAYOUT.plotToLegend
      : legendBaseline - LAYOUT.categoryToLegend[script] - LAYOUT.categoryBaseline[script];
  const plotHeight = Math.max(1, bottom - top);
  const tickLabels = tickLabelsOf(axis, first.percent, primaryAxis?.numberFormat);
  const tickRight = labelsLeft + (primaryAxis?.hidden ? 0 : widest(tickLabels));
  const left = primaryAxis?.hidden ? plotStart : tickRight + LAYOUT.tickGap;
  // 第2軸は右に目盛りの数字を置き、その分だけ描画領域を狭める。目盛り線は第1軸だけ。
  const secondAxis = shared ? axis : second && axisOf(second, secondAxisOptions);
  const secondLabels = secondAxis ? tickLabelsOf(secondAxis, secondary.percent, secondAxisOptions?.numberFormat) : [];
  const secondTitle = secondAxis && secondAxisOptions?.title;
  if (secondAxis)
    right =
      frameRight -
      titleBand(secondTitle) -
      (secondAxisOptions?.hidden ? LAYOUT.padding : LAYOUT.tickLabelLeft + widest(secondLabels) + LAYOUT.tickGap);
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
  if (secondTitle)
    verticalLabel(frameRight - LAYOUT.axisTitleRight[scriptOf([secondTitle])], (top + bottom) / 2 + LAYOUT.axisTitleShift, secondTitle);
  // 分類の軸の線は値0の位置（書き出しの crosses="autoZero"）。目盛り線と同じく系列の下に描く。
  add("line", { x1: left, y1: y(0), x2: right, y2: y(0), stroke: gridColor, "stroke-width": gridWidth });
  const category = plotWidth / chart.categories.length;
  const step = labelStep(chart.categories.length, category, widest(chart.categories) + textSize);
  if (categoryAxis?.gridlines)
    // The lines stand between the categories, and on both ends of the axis.
    for (let i = 0; i <= chart.categories.length; i++) {
      const at = left + category * i;
      add("line", { x1: at, y1: top, x2: at, y2: bottom, stroke: gridColor, "stroke-width": gridWidth });
    }
  chart.categories.forEach((name, i) => {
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
          // The labels at both ends stay centered on their points as in PowerPoint, so half of their white text lies outside the area.
          const baseline = (yy(range.low[i]!) + yy(range.high[i]!)) / 2 + LAYOUT.labelBaseline * textSize;
          const text = chartLabelText(chart, value, i, undefined, series);
          later(() => dataLabel(series, cx(i), baseline, text, "middle", textSize, insideColor));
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
 * The series in the order in which PowerPoint lists them in a legend. It keeps the series of one kind and axis together, in the
 * order of the file, or by kind if there is a second axis. The order follows the picture for bars side by side in a horizontal
 * chart, and in a legend at the side for series that are stacked upward.
 */
function legendSeries(chart: ChartData, side: boolean): ChartData["series"] {
  const kinds = ["area", "bar", "line"];
  const second = chart.series.some((series) => series.secondaryAxis);
  const groups = new Map<string, ChartData["series"]>();
  for (const series of chart.series) {
    const kind = chartSeriesKind(chart, series);
    const rank = second
      ? kinds.indexOf(kind)
      : kind === chart.kind
        ? 0
        : 1 + chart.series.findIndex((s) => chartSeriesKind(chart, s) === kind);
    const key = `${String(rank).padStart(6, "0")}:${series.secondaryAxis ? 1 : 0}`;
    groups.set(key, [...(groups.get(key) ?? []), series]);
  }
  const horizontal = chart.kind === "bar" && chart.direction === "horizontal";
  const stacked = chart.grouping === "stacked" || chart.grouping === "percentStacked";
  return [...groups.keys()].sort().flatMap((key) => {
    const group = groups.get(key)!;
    const upward = side && stacked && !horizontal && chartSeriesKind(chart, group[0]!) === chart.kind;
    return upward || (horizontal && !stacked) ? group.toReversed() : group;
  });
}

/** The space between the entries of a legend in a row. Names of 7 to 130 pt in rows of 2 to 6 entries were measured in PowerPoint. */
function legendGap(names: readonly number[]): number {
  if (names.length < 2) return 0;
  const mean = names.reduce((sum, name) => sum + name, 0) / names.length;
  return 6.05 + 0.164 * mean - (1.1 + 0.025 * mean) / (names.length - 1);
}

/** Breaks a name into lines of a width: between words, and between any two Japanese characters. */
function wrapName(name: string, width: number, size: number): string[] {
  const lines: string[] = [];
  let line = "";
  for (const piece of name.match(/[\u2e80-\u{10ffff}]|[^\s\u2e80-\u{10ffff}]+\s*|\s+/gu) ?? [name]) {
    if (line && textWidth((line + piece).trimEnd(), size) > width) {
      lines.push(line.trimEnd());
      line = "";
    }
    line += piece;
  }
  return [...lines, line];
}

/** The middle of the label of a slice from the middle of the pie. The box of the label touches a circle near the edge of the pie. */
function pieLabelOffset(angle: number, r: number, halfWidth: number, outside: boolean): [number, number] {
  const cos = Math.cos(angle),
    sin = Math.sin(angle),
    circle = r * (outside ? LAYOUT.outerLabelCircle : LAYOUT.innerLabelCircle),
    sign = outside ? 1 : -1;
  const across = Math.min(1, ((outside ? 3 : 1) * Math.abs(cos)) / Math.max(Math.abs(sin), 1e-9)) * (halfWidth + LAYOUT.pieLabelSide),
    along = Math.min(1, Math.abs(sin) / Math.max(Math.abs(cos), 1e-9)) * LAYOUT.pieLabelHalfHeight;
  return [circle * cos + sign * Math.sign(cos) * across, circle * sin + sign * Math.sign(sin) * along];
}

/** 最後の目盛りの数字が枠からはみ出さないよう、描画領域の右端を数字の幅の半分だけ内側にする。 */
function fitRight(right: number, width: number, lastLabel: string, textSize: number): number {
  return Math.min(right, width - LAYOUT.padding - textWidth(lastLabel, textSize) / 2);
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
  const cx = (left + right) / 2,
    cy = (top + bottom) / 2;
  const names = Math.min(
    Math.max(...chart.categories.map((name) => textWidth(name, textSize))),
    (right - left + 2 * LAYOUT.padding) * LAYOUT.radarNameShare,
  );
  const halfWidth = (right - left) / 2,
    halfHeight = (bottom - top) / 2;
  const r = Math.max(
    1,
    Math.min(halfWidth - LAYOUT.radarSide - names, halfHeight - LAYOUT.radarTop[scriptOf(chart.categories.slice(0, 1))]),
  );
  const values = numbers(chart.series.flatMap((s) => s.values));
  // The names do not count for the steps, only the room around the radar.
  const room = Math.min(halfWidth, halfHeight) - LAYOUT.radarTop.latin;
  const axis = axisFor(plainRange(values, valueOptions, 0), valueOptions, (steps) => (steps - 1) * LAYOUT.radarStep * textSize <= room);
  const n = chart.categories.length;
  const angle = (i: number) => -Math.PI / 2 + (Math.PI * 2 * i) / n;
  const at = (v: number, i: number) => {
    const d = ((Math.min(Math.max(v, axis.min), axis.max) - axis.min) / (axis.max - axis.min)) * r;
    return [cx + d * Math.cos(angle(i)), cy + d * Math.sin(angle(i))] as const;
  };
  const ticks = Math.floor((axis.max - axis.min) / axis.step + 1e-9);
  // PowerPoint draws the numbers over the series, which cover them in a filled radar.
  const ticksOnTop: (() => void)[] = [];
  for (let t = 0; t <= ticks; t++) {
    const v = axis.min + t * axis.step;
    if (valueOptions?.gridlines ?? true)
      add("polygon", {
        points: chart.categories.map((_, i) => at(v, i).map(round).join(",")).join(" "),
        fill: "none",
        stroke: gridColor,
        "stroke-width": gridWidth,
      });
    const text = valueOptions?.numberFormat ? formatChartNumber(v, valueOptions.numberFormat) : axisLabel(v, axis.step, axis.min);
    if (!valueOptions?.hidden)
      ticksOnTop.push(() => label(cx - LAYOUT.radarTicks, at(v, 0)[1] + LAYOUT.roundLabelBaseline * textSize, text, "end"));
  }
  const step = labelStep(n, (Math.PI * 2 * r) / n, textSize);
  chart.categories.forEach((name, i) => {
    if (i % step) return;
    const cos = Math.cos(angle(i)),
      sin = Math.sin(angle(i));
    const circle = r * LAYOUT.radarNameCircle;
    // The names above and below the radar are centered on their corner, and the others start beside it.
    if (Math.abs(cos) < 0.1) label(cx, cy + circle * sin + LAYOUT[sin < 0 ? "radarNameAbove" : "radarNameBelow"][scriptOf([name])], name);
    else label(cx + circle * cos, cy + circle * sin + LAYOUT.radarNameBeside, name, cos > 0 ? "start" : "end");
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
  for (const draw of ticksOnTop) draw();
  for (const series of chart.series)
    if (chartSeriesLabels(chart, series))
      series.values.forEach((v, i) => {
        if (v === null) return;
        const [x, y] = at(v, i);
        ctx.dataLabel(
          series,
          x + r * LAYOUT.radarLabelMiddle * Math.cos(angle(i)),
          y + r * LAYOUT.radarLabelMiddle * Math.sin(angle(i)) + LAYOUT.roundLabelBaseline * textSize,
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
