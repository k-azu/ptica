import type { Deck, TextBody, TextExtent } from "@ptica/core/app-api";
import { isVerticalText } from "@ptica/core/engine";
import type { FontMetricsProvider } from "./metrics.ts";
import { renderTextBody, textContext } from "./text.ts";
import { createUnits, EMU_PER_PX } from "./units.ts";

/** A hidden element off the page to lay out text in and measure it. The caller adds it to the page and removes it. */
export function measuringHost(doc: Document): HTMLElement {
  const host = doc.createElement("div");
  Object.assign(host.style, { position: "absolute", visibility: "hidden", pointerEvents: "none", left: "-100000px", top: "0" });
  return host;
}

/** フォントの外接矩形は通常の行送りでも少し重なる。文字高の半分以上が重なる場合だけ通知する。 */
function linesCollide(a: DOMRect, b: DOMRect): boolean {
  return (
    Math.max(a.left, b.left) < Math.min(a.right, b.right) &&
    Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > Math.min(a.height, b.height) / 2
  );
}

function paragraphsOverlap(box: HTMLElement): boolean {
  const doc = box.ownerDocument;
  const range = doc.createRange();
  let previous: DOMRect[] = [];
  for (const lines of box.querySelectorAll(".cx-lines")) {
    const glyphs: DOMRect[] = [];
    const walker = doc.createTreeWalker(lines, 4);
    for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null)
      for (const match of text.data.matchAll(/[^\s\u200b]+/gu)) {
        range.setStart(text, match.index);
        range.setEnd(text, match.index + match[0].length);
        for (const rect of range.getClientRects()) if (rect.width > 0 && rect.height > 0) glyphs.push(rect);
      }
    if (glyphs.length) {
      if (previous.some((a) => glyphs.some((b) => linesCollide(a, b)))) return true;
      previous = glyphs;
    }
  }
  return false;
}

/** 折り返し方向の長さから、余白込みの物理的な幅・高さを測る。フォント読込完了後に使う。 */
export function measureTextBody(
  deck: Deck,
  body: TextBody,
  width: number,
  options: { document?: Document; fontMetrics?: FontMetricsProvider } = {},
): TextExtent {
  const doc = options.document ?? document,
    scale = 1 / EMU_PER_PX;
  const vertical = isVerticalText(body);
  const checkOverlap =
    !vertical &&
    body.paragraphs.length > 1 &&
    body.paragraphs.some(
      ({ lineSpacing, inlines }) => lineSpacing.kind === "points" && inlines.some(({ style }) => style.size > lineSpacing.value),
    );
  const host = measuringHost(doc);
  const measuredBody = body.wrap ? body : { ...body, paragraphs: body.paragraphs.map((p) => ({ ...p, align: "left" as const })) };
  const box = renderTextBody(
    measuredBody,
    textContext(doc, deck, createUnits(scale), { fontMetrics: options.fontMetrics }),
    vertical ? 0 : width * scale,
    vertical ? width * scale : 0,
  );
  Object.assign(box.style, {
    position: "relative",
    inset: "auto",
    width: vertical ? "max-content" : `${width * scale}px`,
    height: vertical ? `${width * scale}px` : "auto",
    justifyContent: "flex-start",
  });
  host.append(box);
  doc.body.append(host);
  try {
    const rect = box.getBoundingClientRect();
    let left = rect.left + body.insets.left * scale,
      right = left,
      bottom = rect.bottom;
    let top = rect.top + body.insets.top * scale;
    if (vertical) {
      left = rect.left;
      right = rect.right;
      bottom = top;
    }
    const range = doc.createRange();
    for (const lines of box.querySelectorAll(".cx-lines")) {
      range.selectNodeContents(lines);
      for (const r of range.getClientRects()) {
        if (vertical) {
          left = Math.min(left, r.left - body.insets.left * scale);
          right = Math.max(right, r.right + body.insets.right * scale);
          if (!body.wrap) {
            top = Math.min(top, r.top);
            bottom = Math.max(bottom, r.bottom);
          }
        } else {
          if (!body.wrap) {
            left = Math.min(left, r.left);
            right = Math.max(right, r.right);
          }
          bottom = Math.max(bottom, r.bottom + body.insets.bottom * scale);
        }
      }
      if (body.wrap) {
        // pre-wrapの改行位置にぶら下がる空白は枠外へ出ても本文の超過ではない。
        // 行高は上で保持し、進行方向の長さだけを空白以外の範囲で測る。非折り返し時の空白幅は保持する。
        const walker = doc.createTreeWalker(lines, 4);
        for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text | null)
          for (const match of text.data.matchAll(/[^ \u3000]+/gu)) {
            range.setStart(text, match.index);
            range.setEnd(text, match.index + match[0].length);
            for (const r of range.getClientRects()) {
              if (vertical) {
                top = Math.min(top, r.top);
                bottom = Math.max(bottom, r.bottom);
              } else {
                left = Math.min(left, r.left);
                right = Math.max(right, r.right);
              }
            }
          }
      }
    }
    // 折り返さない本文の幅は左揃えで測ったが、重なりは実際の配置で確認する。
    if (checkOverlap && !body.wrap)
      for (const [index, paragraph] of box.querySelectorAll<HTMLElement>(".cx-p").entries())
        paragraph.style.textAlign = body.paragraphs[index]!.align;
    return {
      width: Math.ceil((right - left) / scale + (vertical ? 0 : body.insets.left + body.insets.right)),
      height: vertical ? Math.ceil((bottom - top) / scale + body.insets.top + body.insets.bottom) : Math.ceil((bottom - rect.top) / scale),
      ...(checkOverlap && paragraphsOverlap(box) ? { lineOverlap: true } : {}),
    };
  } finally {
    host.remove();
  }
}
