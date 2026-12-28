import { shownElements, tableCellFrame } from "@ptica/core/engine";
import { isChartElement } from "@ptica/extension-chart";
import type { Deck, Frame, SlideElement, TextBody } from "@ptica/extension-office/model";
import type { MeasuredTextBox } from "@ptica/renderer/engine";
import pixelmatch from "pixelmatch";
import { PNG } from "pngjs";
import { compareAnchor, normalize, type TextAnchor } from "./anchors.ts";
import type { MissingContent } from "./content.ts";
import type { RegionReport } from "./regions.ts";

export interface PdfTextItem {
  text: string;
  /** スライド左上を原点とするベースライン座標（px）。 */
  x: number;
  y: number;
  width: number;
  height: number;
  clockwiseDegrees?: number;
}

export interface Limits {
  pixelRatio: number;
  positionPx: number;
  widthPx: number;
  pitchPx: number;
  regionPixelRatio: number;
}

// 初期の検出基準。PowerPoint の全対応環境で保証する許容誤差ではない。
export const DEFAULT_LIMITS: Limits = { pixelRatio: 0.01, positionPx: 1, widthPx: 1, pitchPx: 1, regionPixelRatio: 0.01 };
export const SELF_TEST_LIMITS: Limits = { ...DEFAULT_LIMITS, positionPx: 0.1, widthPx: 0.1, pitchPx: 0.1 };

export function parseLimits(input: unknown, defaults: Limits): Limits {
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new Error("許容値はオブジェクトで指定してください");
  const result = { ...defaults };
  for (const [key, value] of Object.entries(input)) {
    if (
      !Object.hasOwn(defaults, key) ||
      typeof value !== "number" ||
      !Number.isFinite(value) ||
      value < 0 ||
      ((key === "pixelRatio" || key === "regionPixelRatio") && value > 1)
    ) {
      throw new Error(`許容値が不正です: ${key}`);
    }
    result[key as keyof Limits] = value;
  }
  return result;
}

export function assertSameSize(ours: number[], reference: number[], what: string): void {
  if (ours.length !== reference.length || ours.some((n, i) => n !== reference[i])) {
    throw new Error(`${what}が一致しません: Web ${ours.join(" × ")} / 参照 ${reference.join(" × ")}`);
  }
}

/** 異なる描画エンジン同士では1px近傍の輪郭差を分離する。生の差も必ず残す。 */
export function comparePixels(ours: PNG, reference: PNG, distance: 0 | 1 = 0): { ratio: number; rawRatio: number; diff: PNG } {
  assertSameSize([ours.width, ours.height], [reference.width, reference.height], "画像サイズ");
  const { width, height } = ours;
  const diff = new PNG({ width, height });
  const rawChanged = pixelmatch(ours.data, reference.data, diff.data, width, height, { threshold: 0.1 });
  let changed = rawChanged;
  if (distance) {
    const caches = new Map<PNG, Map<number, Uint8Array>>([
      [ours, new Map()],
      [reference, new Map()],
    ]);
    const pixelAt = (png: PNG, x: number, y: number, coverage: boolean) => {
      const at = (y * width + x) * 4;
      if (!coverage) return png.data.subarray(at, at + 4);
      const cache = caches.get(png)!;
      const found = cache.get(at);
      if (found) return found;
      // 1画素の濃い線と2画素に分散した薄い線を、同じインク量として比較する。
      const sum = [0, 0, 0, 0];
      for (let dy = -1; dy <= 1; dy++)
        for (let dx = -1; dx <= 1; dx++) {
          const i = (Math.max(0, Math.min(height - 1, y + dy)) * width + Math.max(0, Math.min(width - 1, x + dx))) * 4;
          const weight = (dx === 0 ? 2 : 1) * (dy === 0 ? 2 : 1);
          for (let c = 0; c < 4; c++) sum[c]! += png.data[i + c]! * weight;
        }
      const pixel = Uint8Array.from(sum, (v) => Math.round(v / 16));
      cache.set(at, pixel);
      return pixel;
    };
    const matches = (a: PNG, b: PNG, x: number, y: number, coverage = false) => {
      const pixel = pixelAt(a, x, y, coverage);
      for (let dy = -distance; dy <= distance; dy++) {
        for (let dx = -distance; dx <= distance; dx++) {
          const bx = x + dx,
            by = y + dy;
          if (bx < 0 || bx >= width || by < 0 || by >= height) continue;
          if (pixelmatch(pixel, pixelAt(b, bx, by, coverage), null, 1, 1, { threshold: 0.1, includeAA: true }) === 0) return true;
        }
      }
      return false;
    };
    for (let y = 0; y < height; y++)
      for (let x = 0; x < width; x++) {
        const at = (y * width + x) * 4;
        if (diff.data[at] !== 255 || diff.data[at + 1] !== 0 || diff.data[at + 2] !== 0) continue;
        // 両方向で確かめ、片側にしかない線や塗りを近傍照合で消さない。
        if (
          (matches(ours, reference, x, y) && matches(reference, ours, x, y)) ||
          (matches(ours, reference, x, y, true) && matches(reference, ours, x, y, true))
        ) {
          changed--;
          diff.data.set([220, 220, 220, 255], at);
        }
      }
  }
  return { ratio: changed / (width * height), rawRatio: rawChanged / (width * height), diff };
}

/** A distance in px for `offset`, a count for the other kinds. */
export interface TextIssue {
  kind: "line-breaks" | "offset" | "unverified";
  amount: number;
  message: string;
}

const unverified = (message: string): TextIssue => ({ kind: "unverified", amount: 1, message });

const mean = (values: number[]) => (values.length ? values.reduce((sum, v) => sum + v, 0) / values.length : null);
const max = (values: number[]) => (values.length ? Math.max(...values) : null);

export function compareLines(ours: PdfTextItem[], reference: PdfTextItem[], limits: Limits) {
  const a = ours.map((l) => normalize(l.text));
  const b = reference.map((l) => normalize(l.text));
  const breaksMatch = a.length > 0 && a.length === b.length && a.every((text, i) => text === b[i]);
  const issues: TextIssue[] = [];
  if (!breaksMatch) {
    const unmatched = withoutCounterpart(a, b).length + withoutCounterpart(b, a).length;
    issues.push({ kind: "line-breaks", amount: Math.max(1, unmatched), message: "行数・文字列・折り返しが一致しません" });
  }
  const widths: number[] = [];
  const positions: number[] = [];
  const pitches: number[] = [];
  const lines: {
    index: number;
    ours: PdfTextItem;
    reference: PdfTextItem;
    dx: number;
    dy: number;
    dWidth: number;
    dPitch: number | null;
  }[] = [];
  if (ours.some(invalidLine) || reference.some(invalidLine)) issues.push(unverified("行の座標が不正です"));
  // 異なる行を対応させた数値には意味がないため、文字列の対応が取れたときだけ測る。
  if (breaksMatch && !issues.length) {
    for (const [i, l] of ours.entries()) {
      const r = reference[i]!;
      widths.push(l.width - r.width);
      positions.push(Math.abs(l.x - r.x), Math.abs(l.y - r.y));
      const dPitch = i ? l.y - ours[i - 1]!.y - (r.y - reference[i - 1]!.y) : null;
      if (dPitch !== null) pitches.push(Math.abs(dPitch));
      lines.push({ index: i + 1, ours: l, reference: r, dx: l.x - r.x, dy: l.y - r.y, dWidth: l.width - r.width, dPitch });
    }
  }
  const widthMax = max(widths.map(Math.abs));
  const positionMax = max(positions);
  const pitchMax = max(pitches);
  if (widthMax !== null && widthMax > limits.widthPx)
    issues.push({ kind: "offset", amount: widthMax, message: "行幅の最大誤差が許容値を超えました" });
  if (positionMax !== null && positionMax > limits.positionPx)
    issues.push({ kind: "offset", amount: positionMax, message: "行位置の最大誤差が許容値を超えました" });
  if (pitchMax !== null && pitchMax > limits.pitchPx)
    issues.push({ kind: "offset", amount: pitchMax, message: "行間の最大誤差が許容値を超えました" });
  return {
    ours: a,
    reference: b,
    breaksMatch,
    widthError: mean(widths),
    widthAbsMean: mean(widths.map(Math.abs)),
    widthMax,
    positionMax,
    pitchError: mean(pitches),
    pitchMax,
    xMax: max(lines.map((l) => Math.abs(l.dx))),
    yMax: max(lines.map((l) => Math.abs(l.dy))),
    lines,
    issues,
  };
}

function invalidLine(line: PdfTextItem): boolean {
  return ![line.x, line.y, line.width, line.height].every(Number.isFinite) || line.width < 0 || line.height < 0;
}

function textBoxes(
  elements: SlideElement[],
  transformed = false,
): { element: { id: string; frame: Frame; text: TextBody }; supported: boolean }[] {
  return elements.flatMap((el) => {
    const moved = transformed || el.frame.rot !== 0 || el.frame.flipH || el.frame.flipV;
    if (el.type === "group") return textBoxes(el.children, moved);
    if (el.type === "table")
      return el.cells.map((cell) => {
        const bounds = tableCellFrame(el, cell);
        return {
          element: { id: cell.id, text: cell.text, frame: { ...el.frame, ...bounds, x: el.frame.x + bounds.x, y: el.frame.y + bounds.y } },
          supported: !moved,
        };
      });
    return el.type === "shape" && el.text ? [{ element: { id: el.id, frame: el.frame, text: el.text }, supported: !moved }] : [];
  });
}

function shownCharts(deck: Deck, slideIndex: number, width: number) {
  const scale = width / deck.slideSize.cx;
  const charts = (elements: SlideElement[]): SlideElement[] =>
    elements.flatMap((el) => (el.type === "group" ? charts(el.children) : isChartElement(el) ? [el] : []));
  return charts(shownElements(deck, deck.slides[slideIndex]!)).map(({ id, frame }) => ({
    elementId: id,
    contains(item: PdfTextItem) {
      const { x, y } = withHorizontalBaseline(item);
      const center = rotated(x + item.width / 2, y - item.height / 2, item.clockwiseDegrees ?? 0);
      return (
        center.x >= frame.x * scale &&
        center.x <= (frame.x + frame.cx) * scale &&
        center.y >= frame.y * scale &&
        center.y <= (frame.y + frame.cy) * scale
      );
    },
  }));
}

function rotated(x: number, y: number, degrees: number) {
  const radians = (degrees * Math.PI) / 180;
  return { x: x * Math.cos(radians) - y * Math.sin(radians), y: x * Math.sin(radians) + y * Math.cos(radians) };
}

function withHorizontalBaseline(item: PdfTextItem): PdfTextItem {
  return { ...item, ...rotated(item.x, item.y, -(item.clockwiseDegrees ?? 0)) };
}

/** Joins the fragments of each label. The two PDFs split the same label at different characters. */
function chartLabels(items: PdfTextItem[]): string[] {
  const labels: { text: string; end: PdfTextItem }[] = [];
  // pdf.js can report the empty space between two labels as an item, which must not join them.
  const visible = items.filter((item) => normalize(item.text)).map(withHorizontalBaseline);
  for (const item of visible.toSorted((a, b) => a.x - b.x)) {
    const label = labels.find(({ end }) => {
      // pdf.js itself joins runs that are -0.2 to 0.6 em apart. Labels that merely overlap are on slightly different baselines.
      const gap = (item.x - end.x - end.width) / item.height;
      return item.clockwiseDegrees === end.clockwiseDegrees && Math.abs(item.y - end.y) < 0.5 && gap > -0.2 && gap < 0.6;
    });
    if (label) {
      label.text += normalize(item.text);
      label.end = item;
    } else labels.push({ text: normalize(item.text), end: item });
  }
  return labels.map((label) => label.text);
}

function withoutCounterpart(labels: string[], counterparts: string[]): string[] {
  const left = [...counterparts];
  return labels.filter((label) => {
    const at = left.indexOf(label);
    if (at >= 0) left.splice(at, 1);
    return at < 0;
  });
}

export function compareChartText(deck: Deck, slideIndex: number, ours: PdfTextItem[], reference: PdfTextItem[], width: number) {
  return shownCharts(deck, slideIndex, width).map(({ elementId, contains }) => {
    const web = chartLabels(ours.filter(contains));
    const expected = chartLabels(reference.filter(contains));
    return { elementId, missingFromWeb: withoutCounterpart(expected, web), missingFromReference: withoutCounterpart(web, expected) };
  });
}

export type ChartTextReport = ReturnType<typeof compareChartText>[number];

/** 変形していないグループの子もスライド座標を持つ。曖昧な対応は合格にしない。 */
export function referenceLines(deck: Deck, slideIndex: number, items: PdfTextItem[], width: number) {
  const scale = width / deck.slideSize.cx;
  const boxes = textBoxes(shownElements(deck, deck.slides[slideIndex]!)).filter((b) => b.supported);
  const charts = shownCharts(deck, slideIndex, width);
  const byBox = new Map<string, PdfTextItem[]>();
  const unreliable = new Set<string>();
  const issues: string[] = [];
  for (const item of items) {
    if (!normalize(item.text) || charts.some((chart) => chart.contains(item))) continue;
    if (invalidLine(item)) {
      issues.push("PDF の文字座標が不正です");
      for (const box of boxes) unreliable.add(box.element.id);
      continue;
    }
    const candidates = boxes
      .flatMap(({ element: b }) => {
        const { x, y, cx: w, cy: h } = b.frame;
        const centerX = item.x + item.width / 2;
        const centerY = item.y - item.height / 2;
        const dy = Math.max(y * scale - centerY, centerY - (y + h) * scale, 0);
        // 単独で抽出されたぶら下げ句読点は、文字の中心が枠外に出る。文字の始点で候補に含める。
        const hanging = /^[、。，．]$/u.test(item.text) && item.x >= x * scale - 2 && item.x <= (x + w) * scale + 2;
        const inside = centerX >= x * scale - 2 && centerX <= (x + w) * scale + 2;
        return (inside || hanging) && dy <= h * scale * 0.5 ? [{ id: b.id, dy }] : [];
      })
      .sort((a, b) => a.dy - b.dy);
    const best = candidates[0];
    if (!best || candidates[1]?.dy === best.dy) {
      issues.push(`PDF の文字を一意に割り当てられません: ${item.text}`);
      for (const candidate of candidates) unreliable.add(candidate.id);
      continue;
    }
    const list = byBox.get(best.id) ?? [];
    list.push(item);
    byBox.set(best.id, list);
  }
  const lines = new Map<string, PdfTextItem[]>();
  for (const [id, list] of byBox) {
    const grouped: PdfTextItem[][] = [];
    for (const item of list.toSorted((a, b) => a.y - b.y)) {
      const line = grouped.find((l) => Math.abs(l[0]!.y - item.y) < Math.max(l[0]!.height, item.height) * 0.5);
      if (line) line.push(item);
      else grouped.push([item]);
    }
    // PDFの描画命令順と読み順は一致するとは限らない。文字境界も行比較と同じ順序で探す。
    byBox.set(
      id,
      grouped.flatMap((line) => line.toSorted((a, b) => a.x - b.x)),
    );
    lines.set(
      id,
      grouped.map((line) => {
        const x = Math.min(...line.map((i) => i.x));
        return {
          text: line
            .toSorted((a, b) => a.x - b.x)
            .map((i) => i.text)
            .join(""),
          x,
          y: line[0]!.y,
          width: Math.max(...line.map((i) => i.x + i.width)) - x,
          height: Math.max(...line.map((i) => i.height)),
        };
      }),
    );
  }
  return { lines, items: byBox, issues, unreliable };
}

export function compareBoxes(
  deck: Deck,
  slideIndex: number,
  layout: MeasuredTextBox[],
  ours: PdfTextItem[],
  reference: PdfTextItem[],
  width: number,
  limits: Limits,
  anchors: TextAnchor[] = [],
) {
  const a = referenceLines(deck, slideIndex, ours, width);
  const b = referenceLines(deck, slideIndex, reference, width);
  const measured = new Map(layout.map((box) => [box.cellId ?? box.elementId, box]));
  const boxes = textBoxes(shownElements(deck, deck.slides[slideIndex]!)).map(({ element, supported }) => {
    const report = compareLines(a.lines.get(element.id) ?? [], b.lines.get(element.id) ?? [], limits);
    const points = anchors
      .filter((p) => p.elementId === element.id)
      .map((p) => compareAnchor(a.items.get(element.id) ?? [], b.items.get(element.id) ?? [], p, limits.positionPx));
    const dom = measured.get(element.id);
    const paragraphs = element.text!.paragraphs;
    const expected = normalize(paragraphs.flatMap((p) => p.inlines.map((i) => (i.type === "text" ? i.text : ""))).join(""));
    const empty = !expected && [a, b].every(({ lines, unreliable }) => !lines.has(element.id) && !unreliable.has(element.id));
    const issues: TextIssue[] = [];
    for (const { text, issue, dx, dy } of points) {
      if (!issue) continue;
      const message = `${text}: ${issue}`;
      if (dx === null || dy === null) issues.push(unverified(message));
      else issues.push({ kind: "offset", amount: Math.max(Math.abs(dx), Math.abs(dy)), message });
    }
    if (!dom) issues.push(unverified("Web のテキストボックスが欠落しています"));
    if (dom?.overflow) issues.push(unverified("Web のテキストが図形からはみ出しています"));
    const actual = normalize(report.ours.join(""));
    let cursor = 0;
    // 箇条書きでは本文の間に記号・番号が入るため、各段落の本文を順に照合する。
    // 記号そのものは参照PDFとの行比較で検査する。
    const bodiesPresent = paragraphs.every((p) => {
      const body = normalize(p.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""));
      const start = actual.indexOf(body, cursor);
      if (start < 0) return false;
      cursor = start + body.length;
      return true;
    });
    const last = paragraphs.at(-1)!;
    const tail = last.inlines.at(-1);
    if (!empty) {
      issues.push(...report.issues);
      if (!supported) issues.push(unverified("回転・反転したテキストの行比較は未対応です"));
      if (!bodiesPresent || (paragraphs.every((p) => p.bullet.kind === "none") && actual !== expected)) {
        issues.push(unverified("Web の PDF の文字列が文書と一致しません"));
      }
      if (!tail || tail.type === "break" || !last.inlines.some((i) => i.type === "text" && i.text.trim())) {
        issues.push(unverified("末尾の空行は PDF から検証できません"));
      }
      if (!a.lines.has(element.id) || !b.lines.has(element.id)) issues.push(unverified("比較する文字を抽出できませんでした"));
    }
    const measurementIssues: string[] = [];
    if (!supported) measurementIssues.push("transformed-text");
    if (a.unreliable.has(element.id) || b.unreliable.has(element.id)) measurementIssues.push("ambiguous-assignment");
    if (!a.lines.has(element.id) || !b.lines.has(element.id)) measurementIssues.push("missing-pdf-text");
    if (!tail || tail.type === "break" || !last.inlines.some((i) => i.type === "text" && i.text.trim()))
      measurementIssues.push("trailing-empty-line");
    if (!bodiesPresent || (paragraphs.every((p) => p.bullet.kind === "none") && actual !== expected))
      measurementIssues.push("document-pdf-text-mismatch");
    if (normalize(report.ours.join("")) !== normalize(report.reference.join(""))) measurementIssues.push("reference-text-mismatch");
    if (points.some((p) => !p.measured)) measurementIssues.push("unmeasured-anchor");
    // 対応が曖昧な文字を、実際の位置ずれと断定しない。従来の厳密な合否は変えない。
    const comparable =
      supported && !a.unreliable.has(element.id) && !b.unreliable.has(element.id) && a.lines.has(element.id) && b.lines.has(element.id);
    const differences: string[] = [];
    if (!dom) differences.push("missing-dom");
    if (dom?.overflow) differences.push("dom-overflow");
    if (comparable && normalize(report.ours.join("")) === normalize(report.reference.join(""))) {
      if (!report.breaksMatch) differences.push("line-breaks");
      if (report.positionMax !== null && report.positionMax > limits.positionPx) differences.push("position");
      if (report.widthMax !== null && report.widthMax > limits.widthPx) differences.push("width");
      if (report.pitchMax !== null && report.pitchMax > limits.pitchPx) differences.push("pitch");
    }
    return {
      elementId: element.id,
      ...report,
      issues,
      empty,
      anchors: points,
      measurementIssues,
      differences,
      passed: issues.length === 0,
    };
  });
  const missing = anchors.filter((p) => !boxes.some((b) => b.elementId === p.elementId));
  return {
    boxes,
    issues: [
      ...a.issues.map((s) => `Web: ${s}`),
      ...b.issues.map((s) => `参照: ${s}`),
      ...missing.map((p) => `文字境界の対象がありません: ${p.elementId}`),
    ],
  };
}

export type BoxReport = ReturnType<typeof compareBoxes>["boxes"][number];

/** 未計測をゼロ誤差として数えず、全項目の合否と個別の誤差を分けて報告する。 */
export function summarizeBoxes(
  boxes: Pick<BoxReport, "passed" | "empty" | "breaksMatch" | "positionMax" | "widthMax" | "pitchMax">[],
  limits: Limits,
) {
  const metric = (key: "positionMax" | "widthMax" | "pitchMax", limit: number) => {
    const values = boxes.flatMap((b) => (b[key] === null ? [] : [b[key]]));
    return { passed: values.filter((v) => v <= limit).length, measured: values.length, max: max(values), mean: mean(values) };
  };
  return {
    total: boxes.length,
    passed: boxes.filter((b) => b.passed).length,
    empty: boxes.filter((b) => b.empty).length,
    breaksMatched: boxes.filter((b) => b.breaksMatch).length,
    position: metric("positionMax", limits.positionPx),
    width: metric("widthMax", limits.widthPx),
    pitch: metric("pitchMax", limits.pitchPx),
  };
}
export interface SlideMeasurements {
  boxes: Pick<BoxReport, "passed">[];
  issues: string[];
  diffRatio: number;
  regions: RegionReport[];
  missingContent: MissingContent[];
  chartTexts: ChartTextReport[];
}

export interface SlideReport extends SlideMeasurements {
  index: number;
  slideId: string;
  boxes: BoxReport[];
  rawRatio: number;
  checks: ReturnType<typeof assessSlide>;
  passed: boolean;
}

export function assessSlide({ boxes, issues, diffRatio, regions, missingContent, chartTexts }: SlideMeasurements, limits: Limits) {
  const content = missingContent.length === 0 && chartTexts.every((c) => !c.missingFromWeb.length && !c.missingFromReference.length);
  const layout = issues.length === 0 && boxes.every((b) => b.passed);
  const appearance = Number.isFinite(diffRatio) && diffRatio <= limits.pixelRatio && regions.every((r) => r.passed);
  return { content, layout, appearance, passed: content && layout && appearance };
}
