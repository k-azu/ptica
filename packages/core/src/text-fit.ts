import { EMU_PER_PX } from "@ptica/drawingml";
import { locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ShapeElement, TextBody } from "./drawing-view.ts";
import { localRectFrame } from "./geometry.ts";
import { shapeTextRect } from "./preset-geometry.ts";

/** Measured text that exceeds its frame by at most 1 px still fits. */
export const FIT_TOLERANCE = EMU_PER_PX;

export interface TextExtent {
  width: number;
  height: number;
  /** 計測器が同じ枠内の文字行の重なりを検出したとき。 */
  lineOverlap?: boolean;
}
/** 第2引数は折り返し方向の長さ（横書きは幅、縦書きは高さ）。戻り値は物理的な幅・高さ。 */
export type TextMeasurer = (body: TextBody, inlineSize: number, slideId?: string) => TextExtent;
export function isVerticalText(body: Pick<TextBody, "vertical">): boolean {
  return body.vertical !== undefined && body.vertical !== "horz";
}
const inlineSize = (body: TextBody, rect: { cx: number; cy: number }) => (isVerticalText(body) ? rect.cy : rect.cx);

/**
 * Room at the end of vertical lines, 2 px at 100 %. In a height that they fill exactly, the browser breaks them earlier at
 * another zoom, where it rounds their length otherwise, and the added lines leave the width.
 */
const LINE_SLACK = 19050;
/** The lowest height at which the text fits in the width. Vertical text needs fewer lines in a greater height. */
export function minimumTextHeight(body: TextBody, width: number, measure: TextMeasurer): number {
  const extent = (text: TextBody, inline: number) => {
    const result = measure(text, inline);
    if (![result.width, result.height].every((n) => Number.isFinite(n) && n >= 0))
      throw new OperationError("invalid-measurement", "Invalid text measurement.");
    return result;
  };
  if (!isVerticalText(body)) return Math.max(1, Math.ceil(extent(body, width).height));
  const unwrapped = extent({ ...body, wrap: false }, 0);
  let low = 1,
    high = Math.max(1, Math.ceil(unwrapped.height));
  if (body.wrap && unwrapped.width <= width)
    while (low < high) {
      const mid = Math.floor((low + high) / 2);
      if (extent(body, mid).width <= width) high = mid;
      else low = mid + 1;
    }
  return body.wrap ? high + LINE_SLACK : high;
}
/** 計測はホストへ委ね、解決済みの高さ・文字サイズを既存Operationで保存する。 */
export function fitTextBox(deck: Deck, id: string, mode: "height" | "shrink", measure: TextMeasurer, minSize = 1200): Operation[] {
  const el = locateElement(deck, id)?.element;
  if (el?.type !== "shape" || !el.text) throw new OperationError("invalid-target", "Select a shape containing text.");
  if (!Number.isSafeInteger(minSize) || minSize < 100 || minSize > 400000)
    throw new OperationError("invalid-size", "Specify a minimum font size between 1 and 4000 points.");
  const body = mode === "height" ? { ...el.text, autofit: { kind: "none" as const } } : el.text,
    rect = shapeTextRect(el);
  const measured = (text: TextBody) => {
    const result = measure(text, inlineSize(text, rect));
    if (![result.width, result.height].every((n) => Number.isFinite(n) && n >= 0))
      throw new OperationError("invalid-measurement", "Invalid text measurement.");
    return result;
  };
  const initial = measured(body);
  if (mode === "height")
    return [
      {
        type: "setElementProps",
        elementId: id,
        props: { frame: { ...el.frame, ...textSize(el, body, measure, false) }, text: { ...body, autofit: { kind: "none" } } },
      },
    ];
  const fits = (size: TextExtent) => size.width <= rect.cx && size.height <= rect.cy;
  if (fits(initial)) return [];
  const scaled = (factor: number): TextBody => ({
    ...body,
    autofit: { kind: "none" },
    paragraphs: body.paragraphs.map((p) => ({
      ...p,
      endStyle: { ...p.endStyle, size: Math.max(Math.min(minSize, p.endStyle.size), Math.round(p.endStyle.size * factor)) },
      inlines: p.inlines.map((i) => ({
        ...i,
        style: { ...i.style, size: Math.max(Math.min(minSize, i.style.size), Math.round(i.style.size * factor)) },
      })),
    })),
  });
  if (!fits(measured(scaled(0))))
    throw new OperationError("text-overflow", "Text exceeds the frame at the minimum font size. Expand the frame or shorten the text.");
  let low = 0,
    high = 1;
  for (let i = 0; i < 16; i++) {
    const mid = (low + high) / 2;
    if (fits(measured(scaled(mid)))) low = mid;
    else high = mid;
  }
  return [{ type: "setElementProps", elementId: id, props: { text: scaled(low) } }];
}

/** 描画専用。文書には元の書式と整数の縮小率を残す。 */
export function resolvedTextBody(body: TextBody): TextBody {
  const scale = body.autofit.kind === "shrinkText" ? (body.autofit.fontScale ?? 100000) : 100000;
  const reduction = body.autofit.kind === "shrinkText" ? (body.autofit.lineSpacingReduction ?? 0) : 0;
  if (scale === 100000 && reduction === 0) return body;
  // PowerPointは自動縮小後のサイズを整数ptへ丸める（24pt×52%=12pt、52.1%=13pt）。
  // 小数のまま測ると幅境界で行数が変わる。縮小しない書式の小数ptは保持する。
  const size = (value: number) => (scale === 100000 ? value : Math.max(100, Math.round((value * scale) / 10000000) * 100));
  return {
    ...body,
    autofit: { kind: "none" },
    paragraphs: body.paragraphs.map((p) => ({
      ...p,
      lineSpacing:
        p.lineSpacing.kind === "percent" && reduction
          ? { kind: "percent", value: Math.max(0, p.lineSpacing.value - reduction) }
          : p.lineSpacing,
      endStyle: { ...p.endStyle, size: size(p.endStyle.size) },
      inlines: p.inlines.map((i) => ({ ...i, style: { ...i.style, size: size(i.style.size) } })),
    })),
  };
}

/** 入力・書式・枠の変更に追従する。元の編集と同じトランザクションに導出操作を加える。 */
export function autoFitTextBox(deck: Deck, id: string, measure: TextMeasurer): Operation[] {
  const element = locateElement(deck, id)?.element;
  if (element?.type !== "shape" || !element.text) return [];
  const body = element.text,
    frame = element.frame,
    rect = shapeTextRect(element);
  if (body.autofit.kind === "none") return [];
  const measureBody = (text: TextBody): TextExtent => {
    const extent = measure(text, inlineSize(text, rect));
    if (![extent.width, extent.height].every((n) => Number.isFinite(n) && n >= 0))
      throw new OperationError("invalid-measurement", "Invalid text measurement.");
    return extent;
  };
  if (body.autofit.kind === "resizeShape") {
    const empty = body.paragraphs.length === 1 && body.paragraphs[0]!.inlines.every((i) => i.type === "text" && !i.text);
    // 入力枠や一般図形は空のときもレイアウトの寸法を保つ。
    if (empty && (!element.textBox || element.placeholder)) return [];
    const emptyMeasure: TextMeasurer = (text, width) => {
      const extent = measure(text, width);
      if (![extent.width, extent.height].every((n) => Number.isFinite(n) && n >= 0))
        throw new OperationError("invalid-measurement", "Invalid text measurement.");
      // 本文へ仮の文字を足さず、1emと内余白を空の枠の幅にする。高さは空段落の実測値を使う。
      return isVerticalText(text)
        ? { ...extent, height: Math.max(extent.height, text.paragraphs[0]!.endStyle.size * 127 + text.insets.top + text.insets.bottom) }
        : { ...extent, width: Math.max(extent.width, text.paragraphs[0]!.endStyle.size * 127 + text.insets.left + text.insets.right) };
    };
    const { cx, cy } = textSize(element, body, empty ? emptyMeasure : measure, !body.wrap);
    if (cx === frame.cx && cy === frame.cy) return [];
    // 拡縮しても、段落の横揃え・縦揃えの基準点を動かさない。回転・反転も同じ基準で扱う。
    const align = body.paragraphs[0]?.align,
      along = align === "center" ? 0.5 : align === "right" ? 1 : 0,
      across = body.anchor === "middle" ? 0.5 : body.anchor === "bottom" ? 1 : 0;
    const vertical = isVerticalText(body),
      fromRight = body.vertical === "eaVert" || body.vertical === "vert" || body.vertical === "wordArtVertRtl";
    const ax = vertical ? (fromRight ? 1 - across : across) : along;
    const ay = vertical ? (body.vertical === "vert270" ? 1 - along : along) : across;
    const local = { x: (frame.cx - cx) * ax, y: (frame.cy - cy) * ay, cx, cy };
    return [{ type: "setElementProps", elementId: id, props: { frame: localRectFrame(frame, local) } }];
  }
  const measuredSizes = new Map<string, boolean>();
  const fits = (scale: number): boolean => {
    const resolved = resolvedTextBody({ ...body, autofit: { ...body.autofit, kind: "shrinkText", fontScale: scale } });
    // 整数ptへ丸めると、異なる縮小率でも同じ描画になる。同じ探索内でDOM計測を繰り返さない。
    const key = resolved.paragraphs.flatMap((p) => [p.endStyle.size, ...p.inlines.map((i) => i.style.size)]).join(",");
    const previous = measuredSizes.get(key);
    if (previous !== undefined) return previous;
    const extent = measureBody(resolved);
    const result = extent.width <= rect.cx && extent.height <= rect.cy;
    measuredSizes.set(key, result);
    return result;
  };
  let scale = 100000;
  if (!fits(scale)) {
    // 収まる最大の縮小率を二分探索する（縮小率が小さいほど収まる前提）。範囲は1〜99999（100%は収まらなかった）。
    let low = 1,
      high = 99999;
    // 入力のたびに呼ばれ、前回の値のままのことが多い。前回の値で範囲を絞ると、多くは2回の計測で決まる。
    const hint = body.autofit.fontScale;
    if (hint !== undefined && hint < 100000) {
      if (!fits(hint)) high = hint - 1;
      else if (hint === high || !fits(hint + 1)) low = high = hint;
      else low = hint + 1;
    }
    while (low < high) {
      const mid = Math.ceil((low + high) / 2);
      if (fits(mid)) low = mid;
      else high = mid - 1;
    }
    scale = low;
  }
  return body.autofit.fontScale === scale
    ? []
    : [{ type: "setTextBodyProps", elementId: id, props: { autofit: { ...body.autofit, kind: "shrinkText", fontScale: scale } } }];
}

/** 標準図形の文字領域に収める。通常のテキストボックスは1回の計測で確定する。 */
function textSize(shape: ShapeElement, body: TextBody, measure: TextMeasurer, width: boolean): { cx: number; cy: number } {
  let frame = shape.frame;
  for (let i = 0; i < 16; i++) {
    const rect = shapeTextRect({ ...shape, frame });
    const extent = measure(body, inlineSize(body, rect));
    if (![extent.width, extent.height].every((n) => Number.isFinite(n) && n >= 0))
      throw new OperationError("invalid-measurement", "Invalid text measurement.");
    const growX = width || isVerticalText(body),
      growY = width || !isVerticalText(body);
    if (shape.geometry === "rect" && !shape.customGeometry)
      return { cx: growX ? Math.max(1, Math.ceil(extent.width)) : frame.cx, cy: growY ? Math.max(1, Math.ceil(extent.height)) : frame.cy };
    const cx = growX ? Math.max(1, Math.ceil((frame.cx * extent.width) / Math.max(1, rect.cx))) : frame.cx;
    const cy = growY ? Math.max(1, Math.ceil((frame.cy * extent.height) / Math.max(1, rect.cy))) : frame.cy;
    if (Math.abs(cx - frame.cx) <= 1 && Math.abs(cy - frame.cy) <= 1) return { cx: Math.max(cx, frame.cx), cy: Math.max(cy, frame.cy) };
    if (cx > 51206400 || cy > 51206400) break;
    frame = { ...frame, cx, cy };
  }
  throw new OperationError("text-overflow", "Text exceeds the shape's text region. Adjust the frame or wrapping.");
}
