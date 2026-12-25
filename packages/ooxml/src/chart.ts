import type { Color } from "@ptica/core/engine";
import {
  AXIS_CHART_KINDS,
  CHART_LABEL_SEPARATOR,
  CHART_STYLE,
  type ChartData,
  chartLabelInside,
  chartLabelPosition,
  chartPointColor,
  chartSeriesKind,
  drawnChart,
  isXyChart,
} from "@ptica/drawingml/chart";
import { writeZip, type ZipEntries } from "@ptica/zip";
import { strToU8 } from "fflate";
import { columnName } from "./chart-workbook.ts";
import { colorXml } from "./color.ts";
import { CHART_LABEL_POSITION, LEGEND_POSITION } from "./enums.ts";
import { type PptxGraphicData, type PptxGraphicFrameContext, type PptxGraphicPart, sdkPart } from "./graphic-frames.ts";
import { DEFAULT_GENERATED_LANGUAGE } from "./language.ts";
import { PackageBuilder, REL } from "./package.ts";
import { attrs, escapeText, NS, XML_DECL } from "./xml.ts";

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const color = (c: Color) => colorXml(c, false);
const fill = (c: Color) => `<a:solidFill>${color(c)}</a:solidFill>`;

export { CHART_STYLE };

function chartPart(chart: ChartData, lang: string, workbook?: Uint8Array): PptxGraphicPart {
  return sdkPart({
    directory: "charts",
    nameHint: "chart",
    extension: "xml",
    contentType: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    data: (context) =>
      chartXml(
        chart,
        context.relate(`${NS.r}/package`, {
          directory: "embeddings",
          nameHint: "chart",
          extension: "xlsx",
          contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          data: workbook ?? chartWorkbook(chart),
        }),
        lang,
      ),
  });
}

/** 系列のキャッシュと編集用のExcelブックを併せてネイティブグラフを出力する。 */
export function chartGraphicFrame(chart: ChartData, context: PptxGraphicFrameContext, workbook?: Uint8Array): PptxGraphicData {
  context.warn(
    "chart-layout-not-exported",
    chart.kind === "bubble"
      ? "Bubble data and settings are exported to PPTX, but the browser does not support absolute size, scale or 3-D display."
      : "PowerPoint recalculates chart label and axis placement, so it may differ from the browser.",
  );
  const id = context.relate(`${NS.r}/chart`, chartPart(chart, context.lang, workbook));
  return { uri: C, xml: `<c:chart xmlns:c="${C}" r:id="${id}"/>` };
}

const textColor = `<a:solidFill>${colorXml(CHART_STYLE.textColor, true)}</a:solidFill>`;
const gridLine = `<c:spPr><a:ln w="${CHART_STYLE.gridWidth}" cap="flat"><a:solidFill>${colorXml(CHART_STYLE.gridColor, true)}</a:solidFill><a:round/></a:ln></c:spPr>`;
const fonts = '<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>';
const textProperties = (size: number, lang: string) =>
  `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0">${textColor}${fonts}</a:defRPr></a:pPr><a:endParaRPr${attrs({ lang })}/></a:p></c:txPr>`;
/** The cached cells of a range. An empty one has no point. */
const cache = (values: readonly (number | string | null)[], numeric = false) =>
  `${numeric ? "<c:formatCode>General</c:formatCode>" : ""}<c:ptCount val="${values.length}"/>${values.map((v, i) => (v === null ? "" : `<c:pt idx="${i}"><c:v>${escapeText(String(v))}</c:v></c:pt>`)).join("")}`;
type Series = ChartData["series"][number];
type SeriesKind = ChartData["kind"];

/** The workbook column of series i. Column A holds the categories. */
const column = (i: number) => columnName(i + 2);
const marker = (symbol: string, c?: Color) =>
  symbol === "none"
    ? '<c:marker><c:symbol val="none"/></c:marker>'
    : `<c:marker><c:symbol val="${symbol}"/><c:size val="${CHART_STYLE.markerSize}"/><c:spPr>${fill(c!)}<a:ln w="9525">${fill(c!)}</a:ln></c:spPr></c:marker>`;
const lineStyle = (c: Color) => `<a:ln w="${CHART_STYLE.lineWidth}" cap="rnd">${fill(c)}<a:round/></a:ln>`;

const numFmt = (code: string, linked: boolean) => `<c:numFmt formatCode="${escapeText(code)}" sourceLinked="${linked ? 1 : 0}"/>`;

/** データラベル。位置は既定でも明示し、PowerPointの種類ごとの既定値に頼らない。 */
function labelsXml(chart: ChartData, kind: SeriesKind, lang: string, series?: Series): string {
  const labels = series ? series.dataLabels : chart.dataLabels;
  if (series?.dataLabels === null) return '<c:dLbls><c:delete val="1"/></c:dLbls>';
  if (!labels) return "";
  const position = chartLabelPosition(chart, kind, series);
  const color = chartLabelInside(kind, position)
    ? `<a:solidFill>${colorXml({ kind: "theme", value: "lt1" }, true)}</a:solidFill>`
    : textColor;
  const flag = (name: string, on: boolean) => `<c:${name} val="${on ? 1 : 0}"/>`;
  return (
    `<c:dLbls>${labels.numberFormat ? numFmt(labels.numberFormat, false) : ""}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>` +
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${CHART_STYLE.textSize}" b="0">${color}${fonts}</a:defRPr></a:pPr><a:endParaRPr${attrs({ lang })}/></a:p></c:txPr>` +
    (position ? `<c:dLblPos val="${CHART_LABEL_POSITION.xml(position)}"/>` : "") +
    flag("showLegendKey", !!labels.legendKey) +
    flag("showVal", labels.value) +
    flag("showCatName", labels.category) +
    flag("showSerName", !!labels.seriesName) +
    flag("showPercent", labels.percent) +
    flag("showBubbleSize", !!labels.bubbleSize) +
    `<c:separator>${escapeText(labels.separator ?? CHART_LABEL_SEPARATOR)}</c:separator></c:dLbls>`
  );
}

/** 1つの系列。要素の順序は種類ごとの CT_*Ser に従う。 */
function seriesXml(chart: ChartData, s: Series, i: number, kind: SeriesKind, lang: string): string {
  const count = chart.categories.length + 1;
  const head = `<c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Sheet1!$${column(i)}$1</c:f><c:strCache>${cache([s.name])}</c:strCache></c:strRef></c:tx>`;
  const categories = `<c:strRef><c:f>Sheet1!$A$2:$A$${count}</c:f><c:strCache>${cache(chart.categories)}</c:strCache></c:strRef>`;
  const values = `<c:numRef><c:f>Sheet1!$${column(i)}$2:$${column(i)}$${count}</c:f><c:numCache>${cache(s.values, true)}</c:numCache></c:numRef>`;
  const cat = `<c:cat>${categories}</c:cat>`,
    val = `<c:val>${values}</c:val>`;
  const labels = labelsXml(chart, kind, lang, s);
  switch (kind) {
    case "bar":
      // 負の値の棒は、指定がないとPowerPointが白抜きで描く。系列の色で塗る。
      return `<c:ser>${head}<c:spPr>${fill(s.color)}</c:spPr><c:invertIfNegative val="0"/>${labels}${cat}${val}</c:ser>`;
    case "line":
      return `<c:ser>${head}<c:spPr>${lineStyle(s.color)}</c:spPr>${marker("circle", s.color)}${labels}${cat}${val}<c:smooth val="0"/></c:ser>`;
    case "area":
      return `<c:ser>${head}<c:spPr>${fill(s.color)}<a:ln><a:noFill/></a:ln></c:spPr>${labels}${cat}${val}</c:ser>`;
    case "radar": {
      const filled = chart.radarStyle === "filled";
      const spPr = filled ? `${fill(s.color)}<a:ln><a:noFill/></a:ln>` : lineStyle(s.color);
      return `<c:ser>${head}<c:spPr>${spPr}</c:spPr>${filled || chart.radarStyle === "standard" ? marker("none") : marker("circle", s.color)}${labels}${cat}${val}</c:ser>`;
    }
    case "scatter":
    case "bubble": {
      const xs = s.xValues ?? chart.xValues;
      const xColumn = s.xValues ? column(chart.series.length + i) : "A";
      const x = xs
        ? `<c:numRef><c:f>Sheet1!$${xColumn}$2:$${xColumn}$${count}</c:f><c:numCache>${cache(xs, true)}</c:numCache></c:numRef>`
        : categories;
      const spPr = chart.scatterLines ? lineStyle(s.color) : '<a:ln w="25400" cap="rnd"><a:noFill/><a:round/></a:ln>';
      if (kind === "bubble") {
        const sizeColumn = column(chart.series.length + (chart.series.some((s) => s.xValues) ? chart.series.length : 0) + i);
        const sizes = `<c:numRef><c:f>Sheet1!$${sizeColumn}$2:$${sizeColumn}$${count}</c:f><c:numCache>${cache(s.bubbleSizes!, true)}</c:numCache></c:numRef>`;
        return `<c:ser>${head}<c:spPr>${fill(s.color)}<a:ln><a:noFill/></a:ln></c:spPr>${s.bubbleInvertIfNegative === undefined ? "" : `<c:invertIfNegative val="${s.bubbleInvertIfNegative ? 1 : 0}"/>`}${labels}<c:xVal>${x}</c:xVal><c:yVal>${values}</c:yVal><c:bubbleSize>${sizes}</c:bubbleSize><c:bubble3D val="${s.bubble3D ? 1 : 0}"/></c:ser>`;
      }
      return `<c:ser>${head}<c:spPr>${spPr}</c:spPr>${marker("circle", s.color)}${labels}<c:xVal>${x}</c:xVal><c:yVal>${values}</c:yVal><c:smooth val="0"/></c:ser>`;
    }
    default: {
      const points = chart.categories
        .map((_, j) => `<c:dPt><c:idx val="${j}"/><c:spPr>${fill(chartPointColor(s, j))}</c:spPr></c:dPt>`)
        .join("");
      return `<c:ser>${head}<c:spPr>${fill(s.color)}</c:spPr>${points}${labels}${cat}${val}</c:ser>`;
    }
  }
}

/** 系列の組（同じ種類・同じ値の軸）。最初の組はグラフの種類の第1軸。 */
function seriesGroups(chart: ChartData) {
  const groups: { kind: SeriesKind; secondary: boolean; series: { s: Series; i: number }[] }[] = [];
  const add = (kind: SeriesKind, secondary: boolean, s: Series, i: number) => {
    let group = groups.find((g) => g.kind === kind && g.secondary === secondary);
    if (!group) {
      group = { kind, secondary, series: [] };
      groups.push(group);
    }
    group.series.push({ s, i });
  };
  groups.push({ kind: chart.kind, secondary: false, series: [] });
  for (const [i, s] of chart.series.entries()) add(chartSeriesKind(chart, s), AXIS_CHART_KINDS.has(chart.kind) && !!s.secondaryAxis, s, i);
  return groups.filter((g) => g.series.length);
}

/** lang is the language of the chart's text: the document's language, from PptxGraphicFrameContext.lang. */
export function chartXml(data: ChartData, workbookRelId = "rId1", lang = DEFAULT_GENERATED_LANGUAGE): string {
  const chart = drawnChart(data);
  const groups = seriesGroups(chart);
  const horizontal = chart.direction === "horizontal";
  const percent = chart.grouping === "percentStacked";
  const groupXml = groups
    .map(({ kind, secondary, series }) => {
      const ser = series.map(({ s, i }) => seriesXml(chart, s, i, kind, lang)).join("") + labelsXml(chart, kind, lang);
      const axes = secondary ? '<c:axId val="3"/><c:axId val="4"/>' : '<c:axId val="1"/><c:axId val="2"/>';
      // 重ね方はグラフの種類と同じ種類の系列に使う。複合グラフの他の種類は並べる。
      const grouping = kind === chart.kind && chart.grouping !== "clustered" ? chart.grouping : undefined;
      switch (kind) {
        case "bar":
          return `<c:barChart><c:barDir val="${horizontal ? "bar" : "col"}"/><c:grouping val="${grouping ?? "clustered"}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${CHART_STYLE.gapWidth}"/><c:overlap val="${grouping ? 100 : 0}"/>${axes}</c:barChart>`;
        case "line":
          return `<c:lineChart><c:grouping val="${grouping ?? "standard"}"/><c:varyColors val="0"/>${ser}<c:marker val="1"/><c:smooth val="0"/>${axes}</c:lineChart>`;
        case "area":
          return `<c:areaChart><c:grouping val="${grouping ?? "standard"}"/><c:varyColors val="0"/>${ser}${axes}</c:areaChart>`;
        case "radar":
          return `<c:radarChart><c:radarStyle val="${chart.radarStyle ?? "marker"}"/><c:varyColors val="0"/>${ser}${axes}</c:radarChart>`;
        case "scatter":
          return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${axes}</c:scatterChart>`;
        case "bubble":
          return `<c:bubbleChart><c:varyColors val="0"/>${ser}<c:bubbleScale val="${chart.bubbleScale ?? 100}"/><c:showNegBubbles val="${chart.showNegativeBubbles ? 1 : 0}"/><c:sizeRepresents val="${chart.bubbleSizeRepresents ?? "area"}"/>${axes}</c:bubbleChart>`;
        case "doughnut":
          return `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="${chart.holeSize ?? 50}"/></c:doughnutChart>`;
        default:
          return `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
      }
    })
    .join("");
  const round = chart.kind === "pie" || chart.kind === "doughnut";
  const common = '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>';
  type Axis = ChartData["valueAxis"];
  const scaling = (axis: Axis) =>
    `<c:scaling><c:orientation val="minMax"/>${axis?.max !== undefined ? `<c:max val="${axis.max}"/>` : ""}${axis?.min !== undefined ? `<c:min val="${axis.min}"/>` : ""}</c:scaling>`;
  const gridlines = (on: boolean) => (on ? `<c:majorGridlines>${gridLine}</c:majorGridlines>` : "");
  // 縦に置く軸のラベルは、PowerPointの既定と同じく左へ90度回す。
  const axisTitle = (axis: Axis, position: string) =>
    axis?.title
      ? `<c:title><c:tx><c:rich><a:bodyPr${position === "l" || position === "r" ? ' rot="-5400000" vert="horz"' : ""}/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${CHART_STYLE.textSize}" b="0">${textColor}${fonts}</a:defRPr></a:pPr><a:r><a:rPr${attrs({ lang })} sz="${CHART_STYLE.textSize}" b="0"/><a:t>${escapeText(axis.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
      : "";
  const categoryAxis = (id: number, cross: number, position: string, deleted: boolean, axis?: Axis) =>
    `<c:catAx><c:axId val="${id}"/>${scaling(undefined)}<c:delete val="${deleted || axis?.hidden ? 1 : 0}"/><c:axPos val="${position}"/>${gridlines(!!axis?.gridlines)}${axisTitle(axis, position)}${numFmt("General", true)}${common}${gridLine}<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const valueAxis = (
    id: number,
    cross: number,
    position: string,
    options: { grid: boolean; crosses: string; between: string; format: string; axis: Axis },
  ) =>
    `<c:valAx><c:axId val="${id}"/>${scaling(options.axis)}<c:delete val="${options.axis?.hidden ? 1 : 0}"/><c:axPos val="${position}"/>${gridlines(options.axis?.gridlines ?? options.grid)}${axisTitle(options.axis, position)}${numFmt(options.axis?.numberFormat ?? options.format, false)}${common}<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="${cross}"/><c:crosses val="${options.crosses}"/><c:crossBetween val="${options.between}"/>${options.axis?.majorUnit !== undefined ? `<c:majorUnit val="${options.axis.majorUnit}"/>` : ""}</c:valAx>`;
  let axisXml = "";
  if (chart.kind === "scatter" || chart.kind === "bubble")
    axisXml =
      valueAxis(1, 2, "b", { grid: false, crosses: "autoZero", between: "midCat", format: "General", axis: chart.categoryAxis }) +
      valueAxis(2, 1, "l", { grid: true, crosses: "autoZero", between: "midCat", format: "General", axis: chart.valueAxis });
  else if (!round) {
    const axisFormat = (secondary: boolean) =>
      percent && groups.some((g) => g.secondary === secondary && g.kind === chart.kind) ? "0%" : "General";
    const format = axisFormat(false);
    axisXml =
      categoryAxis(1, 2, horizontal ? "l" : "b", false, chart.categoryAxis) +
      valueAxis(2, 1, horizontal ? "b" : "l", { grid: true, crosses: "autoZero", between: "between", format, axis: chart.valueAxis });
    if (groups.some((g) => g.secondary))
      axisXml +=
        categoryAxis(3, 4, horizontal ? "r" : "b", true) +
        valueAxis(4, 3, horizontal ? "t" : "r", {
          grid: false,
          crosses: "max",
          between: "between",
          format: axisFormat(true),
          axis: chart.secondaryValueAxis,
        });
  }
  const title = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${CHART_STYLE.titleSize}" b="0">${textColor}${fonts}</a:defRPr></a:pPr><a:r><a:rPr${attrs({ lang })} sz="${CHART_STYLE.titleSize}" b="0"/><a:t>${escapeText(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
    : "";
  const legend = chart.legend ?? (round ? "right" : "bottom");
  const legendXml = legend === "none" ? "" : `<c:legend><c:legendPos val="${LEGEND_POSITION.xml(legend)}"/><c:overlay val="0"/></c:legend>`;
  // Without this, PowerPoint draws an empty cell as 0.
  const empty = chart.series.some(({ values }) => values.includes(null));
  const blanks = empty ? '<c:dispBlanksAs val="gap"/>' : "";
  const style = chart.style;
  const styleXml = !style
    ? ""
    : style.modern === undefined
      ? `<c:style val="${style.legacy}"/>`
      : `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><mc:Choice Requires="c14"><c14:style val="${style.modern}"/></mc:Choice><mc:Fallback><c:style val="${style.legacy}"/></mc:Fallback></mc:AlternateContent>`;
  return `${XML_DECL}<c:chartSpace xmlns:c="${C}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:lang${attrs({ val: lang })}/>${styleXml}<c:chart>${title}<c:autoTitleDeleted val="${chart.title ? 0 : 1}"/><c:plotArea><c:layout/>${groupXml}${axisXml}</c:plotArea>${legendXml}<c:plotVisOnly val="1"/>${blanks}</c:chart>${textProperties(CHART_STYLE.textSize, lang)}<c:externalData r:id="${workbookRelId}"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
}

/**
 * The workbook in which a person edits the chart in PowerPoint. Its first columns are what the chart refers to. The values
 * that this kind of chart does not draw follow them, so that the person has them for another kind there too.
 */
export function chartWorkbook(chart: ChartData): Uint8Array {
  const { series, categories, xValues } = chart;
  const xy = isXyChart(chart.kind);
  const ownX = series.some((s) => s.xValues);
  const sizes = chart.kind === "bubble" || series.some((s) => s.bubbleSizes);
  // The X values of a scatter chart are in the column of the categories, as numbers, where xVal refers to.
  const first = (xy && xValues) || categories;
  const rows: (string | number | null)[][] = [
    [
      "項目",
      ...series.map((s) => s.name),
      ...(ownX ? series.map((s) => `${s.name} X`) : []),
      ...(sizes ? series.map((s) => `${s.name} 大きさ`) : []),
      ...(xValues && !xy ? ["X"] : []),
    ],
    ...categories.map((_, i) => [
      first[i]!,
      ...series.map((s) => s.values[i]!),
      ...(ownX ? series.map((s) => (s.xValues ?? xValues)?.[i] ?? (s.xValues || xValues ? null : i + 1)) : []),
      ...(sizes ? series.map((s) => (s.bubbleSizes ? s.bubbleSizes[i]! : 1)) : []),
      ...(xValues && !xy ? [xValues[i]!] : []),
    ]),
  ];
  const cell = (value: string | number | null, ref: string) => {
    if (value === null) return "";
    if (typeof value === "number") return `<c r="${ref}"><v>${value}</v></c>`;
    return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeText(value)}</t></is></c>`;
  };
  const pkg = new PackageBuilder();
  pkg.addRootRel({ id: "rId1", type: REL.officeDocument, target: "xl/workbook.xml" });
  pkg.addPart(
    "xl/workbook.xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    `${XML_DECL}<workbook xmlns="${S}" xmlns:r="${NS.r}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    [{ id: "rId1", type: `${NS.r}/worksheet`, target: "worksheets/sheet1.xml" }],
  );
  pkg.addPart(
    "xl/worksheets/sheet1.xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    `${XML_DECL}<worksheet xmlns="${S}"><sheetData>${rows.map((row, r) => `<row r="${r + 1}">${row.map((value, c) => cell(value, `${columnName(c + 1)}${r + 1}`)).join("")}</row>`).join("")}</sheetData></worksheet>`,
  );
  const files: ZipEntries = {};
  for (const [path, data] of pkg.files()) files[path] = typeof data === "string" ? strToU8(data) : data;
  return writeZip(files);
}
