// 描いたテキストの行の位置を取り出す。PowerPointの描画結果との比較（tests/visual）に使う。
// ブラウザの上でだけ動く（レイアウトの計算が必要なため）。
import { textAxes } from "./text-axes.ts";

export interface MeasuredLine {
  text: string;
  /** スライドの左上からの位置（px）。 */
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface MeasuredTextBox {
  elementId: string;
  /** 表の場合はセルのID。elementIdは表のID。 */
  cellId?: string;
  /** 段落ごとの行。 */
  paragraphs: MeasuredLine[][];
  /** テキストが図形の枠からはみ出しているか（横書きは上下、縦書きは上下左右）。 */
  overflow: boolean;
}

export function measureTextLayout(slide: HTMLElement): MeasuredTextBox[] {
  const origin = slide.getBoundingClientRect();
  const out: MeasuredTextBox[] = [];
  for (const element of slide.querySelectorAll<HTMLElement>(".cx-element, .cx-cell")) {
    const text = element.querySelector<HTMLElement>(":scope > .cx-text");
    if (!text) continue;
    const paragraphs = [...text.querySelectorAll<HTMLElement>(":scope > .cx-p")].map((p) => measureParagraph(p, origin));
    const box = element.getBoundingClientRect();
    const content = contentRect(text);
    out.push({
      elementId: element.dataset.elementId ?? element.parentElement!.dataset.elementId!,
      ...(element.dataset.cellId ? { cellId: element.dataset.cellId } : {}),
      paragraphs,
      overflow:
        content !== null &&
        (content.top < box.top - 0.5 ||
          content.bottom > box.bottom + 0.5 ||
          (textAxes(text).vertical && (content.left < box.left - 0.5 || content.right > box.right + 0.5))),
    });
  }
  return out;
}

function measureParagraph(p: HTMLElement, origin: DOMRect): MeasuredLine[] {
  const lines: MeasuredLine[] = [];
  const vertical = textAxes(p).vertical;
  const range = p.ownerDocument.createRange();
  const walker = p.ownerDocument.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    // 箇条書きの記号、段落末の高さ確保用の文字、ぶら下げ用の空白は数えない。
    if (node.parentElement?.closest(".cx-bullet, [data-end], [data-hang]")) continue;
    const text = node.data;
    for (let i = 0; i < text.length; ) {
      const cp = text.codePointAt(i)!;
      const len = cp > 0xffff ? 2 : 1;
      range.setStart(node, i);
      range.setEnd(node, i + len);
      const rect = [...range.getClientRects()].find((r) => r.width > 0 || r.height > 0);
      if (rect) addChar(lines, text.slice(i, i + len), rect, origin, vertical);
      i += len;
    }
  }
  return lines.map((l) => ({ ...l, text: l.text.replace(/\s+$/u, "") }));
}

/** 文字を行に加える。直前の文字より下に始まっていれば新しい行とみなす。 */
function addChar(lines: MeasuredLine[], ch: string, r: DOMRect, origin: DOMRect, vertical: boolean): void {
  const x = r.left - origin.left;
  const y = r.top - origin.top;
  const last = lines.at(-1);
  if (last && (vertical ? Math.abs(x - last.x) < Math.max(last.width, r.width) * 0.5 : y < last.y + last.height * 0.5)) {
    last.text += ch;
    // 空白は幅に入れない（行末の空白は折り返しに使われるだけで、見える幅ではない）。
    if (/\s/u.test(ch)) return;
    const right = Math.max(last.x + last.width, x + r.width);
    const bottom = Math.max(last.y + last.height, y + r.height);
    last.x = Math.min(last.x, x);
    last.width = right - last.x;
    if (vertical) {
      last.y = Math.min(last.y, y);
      last.height = bottom - last.y;
    } else last.height = Math.max(last.height, r.height);
    return;
  }
  lines.push({ text: ch, x, y, width: r.width, height: r.height });
}

function contentRect(text: HTMLElement): { top: number; bottom: number; left: number; right: number } | null {
  const paragraphs = text.querySelectorAll<HTMLElement>(":scope > .cx-p");
  if (!paragraphs.length) return null;
  const rects = [...paragraphs].map((p) => p.getBoundingClientRect());
  return {
    top: Math.min(...rects.map((r) => r.top)),
    bottom: Math.max(...rects.map((r) => r.bottom)),
    left: Math.min(...rects.map((r) => r.left)),
    right: Math.max(...rects.map((r) => r.right)),
  };
}
