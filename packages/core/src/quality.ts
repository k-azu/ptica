import { OperationError } from "./apply.ts";
import type { Deck, SlideElement, TextBody } from "./drawing-view.ts";
import { walkElements } from "./element-traits.ts";
import { visualBounds } from "./geometry.ts";
import { imageSource, visibleImageSize } from "./image.ts";
import { isElementVisible } from "./page-numbering.ts";
import { shapeTextRect } from "./preset-geometry.ts";
import { tableCellFrame } from "./table.ts";
import { FIT_TOLERANCE, isVerticalText, type TextExtent, type TextMeasurer } from "./text-fit.ts";

export interface SlideIssue {
  code: "outside-slide" | "text-overflow" | "text-line-overlap" | "image-distorted";
  elementId: string;
  cellId?: string;
  message: string;
  /** 寸法・超過量・修正量はEMU。文字の寸法は回転前の要素／セル座標。 */
  available?: TextExtent;
  required?: TextExtent;
  excess?: TextExtent;
  overflow?: { left: number; top: number; right: number; bottom: number };
  /**
   * text-overflow で、超過が文字の内側余白の範囲に収まり、文字自体は枠の中に描かれる。
   * 見た目では収まって見えるが、フォントの差で枠外に出やすいので、検査では不足として返す。
   */
  withinInsets?: boolean;
  suggestions: {
    action: "move" | "resize" | "resize-text" | "resize-cell" | "shorten-text" | "increase-line-spacing";
    message: string;
    dx?: number;
    dy?: number;
    width?: number;
    height?: number;
  }[];
}
/** 診断は変更を行わない。文字計測がないホストでは幾何だけを検査する。 */
export function inspectSlide(deck: Deck, slideId: string, measure?: TextMeasurer): { issues: SlideIssue[]; textMeasured: boolean } {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Slide to inspect not found.");
  const issues: SlideIssue[] = [];
  for (const el of slide.elements) {
    if (!isElementVisible(deck, slide, el)) continue;
    const b = visualBounds(el);
    if (b.x < 0 || b.y < 0 || b.x + b.cx > deck.slideSize.cx || b.y + b.cy > deck.slideSize.cy)
      issues.push({
        code: "outside-slide",
        elementId: el.id,
        message: "The element frame extends beyond the slide.",
        overflow: {
          left: Math.max(0, -b.x),
          top: Math.max(0, -b.y),
          right: Math.max(0, b.x + b.cx - deck.slideSize.cx),
          bottom: Math.max(0, b.y + b.cy - deck.slideSize.cy),
        },
        suggestions:
          b.cx <= deck.slideSize.cx && b.cy <= deck.slideSize.cy
            ? [
                {
                  action: "move",
                  message: "Move the frame inside the slide.",
                  dx: Math.max(0, Math.min(b.x, deck.slideSize.cx - b.cx)) - b.x,
                  dy: Math.max(0, Math.min(b.y, deck.slideSize.cy - b.cy)) - b.y,
                },
              ]
            : [
                {
                  action: "resize",
                  message: "Shrink the visual bounds to fit the slide, then adjust the position.",
                  width: deck.slideSize.cx,
                  height: deck.slideSize.cy,
                },
              ],
      });
    if (el.type === "image") {
      // 見えている範囲（切り抜き後）と枠の縦横比が違えば、描画で画像が伸び縮みしている。
      const asset = imageSource(deck, el);
      if (asset && el.frame.cx > 0 && el.frame.cy > 0) {
        const visible = visibleImageSize(asset, el.crop);
        const expected = visible.pixelWidth / visible.pixelHeight,
          actual = el.frame.cx / el.frame.cy;
        if (Math.abs(actual / expected - 1) > 0.02) {
          const region = {
            x: Math.round((asset.pixelWidth * el.crop.left) / 100000),
            y: Math.round((asset.pixelHeight * el.crop.top) / 100000),
            width: Math.round(visible.pixelWidth),
            height: Math.round(visible.pixelHeight),
          };
          issues.push({
            code: "image-distorted",
            elementId: el.id,
            message: `The visible image region (x=${region.x} y=${region.y}, ${region.width}×${region.height}px in the original) and frame have aspect ratios differing by ${Math.round(Math.abs(actual / expected - 1) * 100)}%, which distorts the image.`,
            suggestions: [
              {
                action: "resize",
                message: "Keep the width and adjust the height to match the visible aspect ratio, or use crop to fit the frame.",
                width: el.frame.cx,
                height: Math.round(el.frame.cx / expected),
              },
            ],
          });
        }
      }
    }
  }
  const check = (el: SlideElement, body: TextBody, width: number, height: number, cellId?: string) => {
    if (!measure) return;
    const vertical = isVerticalText(body);
    const extent = measure(body, vertical ? height : width);
    if (extent.lineOverlap)
      issues.push({
        code: "text-line-overlap",
        elementId: el.id,
        ...(cellId ? { cellId } : {}),
        message: "Text lines overlap in this frame.",
        suggestions: [{ action: "increase-line-spacing", message: "Increase line spacing or restore standard spacing (100%)." }],
      });
    if (extent.width <= width + FIT_TOLERANCE && extent.height <= height + FIT_TOLERANCE) return;
    const excess = { width: Math.max(0, extent.width - width), height: Math.max(0, extent.height - height) };
    // 計測の高さは上下の内側余白を含む。縦揃えの側に溢れる分が余白以内なら、文字は枠の中に描かれる。
    const { top, bottom, left, right } = body.insets;
    const a = vertical ? left : top,
      b = vertical ? right : bottom;
    const fromRight = body.vertical === "eaVert" || body.vertical === "vert" || body.vertical === "wordArtVertRtl";
    const start = vertical && fromRight ? b : a,
      end = vertical && fromRight ? a : b;
    const room = body.anchor === "top" ? end : body.anchor === "bottom" ? start : Math.min(start, end) * 2;
    const withinInsets = vertical
      ? excess.height <= FIT_TOLERANCE && excess.width <= room + FIT_TOLERANCE
      : excess.width <= FIT_TOLERANCE && excess.height <= room + FIT_TOLERANCE;
    // 図形の文字領域は枠より小さいことがある。枠の寸法は文字領域の超過分を加えた値を返す。
    const frame = el.type === "shape" && !cellId ? el.frame : { cx: width, cy: height };
    issues.push({
      code: "text-overflow",
      elementId: el.id,
      ...(cellId ? { cellId } : {}),
      message: withinInsets
        ? "Text extends into the frame padding. The glyphs render inside the frame, but the lines exceed the available height."
        : "Text overflows the frame.",
      available: { width, height },
      required: extent,
      excess,
      ...(withinInsets ? { withinInsets } : {}),
      suggestions: [
        {
          action: cellId ? "resize-cell" : "resize-text",
          message: cellId
            ? "Increase the cell row heights or column widths and remeasure. Merged cells use their combined dimensions."
            : "Expand the frame and remeasure. width and height are frame dimensions. The font size is preserved.",
          width: frame.cx + excess.width,
          height: frame.cy + excess.height,
        },
        { action: "shorten-text", message: "Shorten the text if the frame cannot be resized." },
      ],
    });
  };
  walkElements(slide.elements, (el) => {
    if (!isElementVisible(deck, slide, el)) return false;
    if (
      el.type === "shape" &&
      // 空の段落にも行高や余白がある。文字や箇条書きの記号が見える図形だけを検査する。
      el.text?.paragraphs.some((p) => p.bullet.kind !== "none" || p.inlines.some((run) => run.type === "text" && run.text.trim()))
    ) {
      const rect = shapeTextRect(el);
      check(el, el.text, rect.cx, rect.cy);
    } else if (el.type === "table")
      for (const cell of el.cells) {
        const f = tableCellFrame(el, cell);
        check(el, cell.text, f.cx, f.cy, cell.id);
      }
  });
  return { issues, textMeasured: Boolean(measure) };
}
