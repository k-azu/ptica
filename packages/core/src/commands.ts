// 意図を表す高レベルのコマンド。現在のドキュメントを見て、低レベルの操作の列に展開する。
// 結果は Editor.transact や Editor.propose にそのまま渡せる。
import { getTextBody, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, Paragraph, SlideElement, TextStyle } from "./drawing-view.ts";
import { walkElements } from "./element-traits.ts";
import { type Rect, visualBounds } from "./geometry.ts";
import { slideSpace } from "./slide-space.ts";
import { resolvePosition, styleAt, textLength } from "./text.ts";
import type { TextLocation } from "./text-format.ts";

function requireElements(deck: Deck, ids: string[]): SlideElement[] {
  return ids.map((id) => {
    const loc = locateElement(deck, id);
    if (!loc) throw new OperationError("not-found", `Element not found: ${id}`);
    return loc.element;
  });
}

// ---------------------------------------------------------------------------
// テキスト

/**
 * pos に文字列を挿入する。"\n" は段落の区切りになる。
 * 書式は挿入位置の直前の文字に合わせ、新しい段落は挿入位置の段落の書式を引き継ぐ。
 */
export function insertText(deck: Deck, location: TextLocation, pos: number, text: string): Operation[] {
  return replaceTextRange(deck, location, pos, pos, text);
}

/**
 * [from, to) を文字列で置き換える（テキストの入力で選択範囲を上書きするとき）。"\n" は段落の区切りになる。
 * 書式は from の直前の文字に合わせる。何も変わらないときは空の配列を返す。
 */
export function replaceTextRange(deck: Deck, location: TextLocation, from: number, to: number, text: string): Operation[] {
  if (from === to && text === "") return [];
  const { elementId, cellId, textSlot } = location;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const { index } = resolvePosition(body, from);
  return [
    {
      type: "replaceText",
      elementId,
      ...(cellId ? { cellId } : {}),
      ...(textSlot ? { textSlot } : {}),
      from,
      to,
      paragraphs: toParagraphs(text, body.paragraphs[index]!, styleAt(body, from)),
    },
  ];
}

/** [from, to) を段落内の改行（PowerPoint の Shift+Enter）で置き換える。 */
export function insertLineBreak(deck: Deck, location: TextLocation, from: number, to: number): Operation[] {
  const { elementId, cellId, textSlot } = location;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const { index } = resolvePosition(body, from);
  const paragraph: Paragraph = { ...body.paragraphs[index]!, inlines: [{ type: "break", style: styleAt(body, from) }] };
  return [
    { type: "replaceText", elementId, ...(cellId ? { cellId } : {}), ...(textSlot ? { textSlot } : {}), from, to, paragraphs: [paragraph] },
  ];
}

function toParagraphs(text: string, base: Paragraph, style: TextStyle): Paragraph[] {
  return text.split(/\r\n|\r|\n/).map((line, index) => ({
    ...base,
    ...(index && base.bullet.kind === "number" ? { bullet: { ...base.bullet, restart: false } } : {}),
    inlines: line ? [{ type: "text", text: line, style }] : [],
    endStyle: style,
  }));
}

/** [from, to) を削除する。 */
export function deleteText(deck: Deck, location: TextLocation, from: number, to: number): Operation[] {
  if (from === to) return [];
  const { elementId, cellId, textSlot } = location;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const { index } = resolvePosition(body, from);
  return [
    {
      type: "replaceText",
      elementId,
      ...(cellId ? { cellId } : {}),
      ...(textSlot ? { textSlot } : {}),
      from,
      to,
      paragraphs: [{ ...body.paragraphs[index]!, inlines: [] }],
    },
  ];
}

/** テキスト全体を置き換える。書式は先頭の文字と先頭の段落に合わせる。 */
export function setPlainText(deck: Deck, location: TextLocation, text: string): Operation[] {
  const { elementId, cellId, textSlot } = location;
  const body = getTextBody(deck, elementId, cellId, textSlot);
  const paragraphs = toParagraphs(text, body.paragraphs[0]!, styleAt(body, 0));
  return [
    {
      type: "replaceText",
      elementId,
      ...(cellId ? { cellId } : {}),
      ...(textSlot ? { textSlot } : {}),
      from: 0,
      to: textLength(body),
      paragraphs,
    },
  ];
}

// ---------------------------------------------------------------------------
// 配置

/** 要素を平行移動する操作。グループは自身の frame と子をすべて動かす。 */
export function translate(el: SlideElement, dx: number, dy: number): Operation[] {
  if (dx === 0 && dy === 0) return [];
  const operations: Operation[] = [];
  walkElements([el], (e) => {
    operations.push({ type: "setElementProps", elementId: e.id, props: { frame: { ...e.frame, x: e.frame.x + dx, y: e.frame.y + dy } } });
  });
  return operations;
}

export function moveBy(deck: Deck, ids: string[], dx: number, dy: number): Operation[] {
  return requireElements(deck, ids).flatMap((el) => translate(el, Math.round(dx), Math.round(dy)));
}

export type AlignEdge = "left" | "center" | "right" | "top" | "middle" | "bottom";

/**
 * Aligns the bounding boxes of elements as they look on the slide, also inside groups. Without a target, aligns them to
 * the box around all of them.
 */
export function align(deck: Deck, ids: string[], edge: AlignEdge, target?: Rect): Operation[] {
  const space = slideSpace(deck, ids);
  const elements = requireElements(space.deck, ids);
  const boxes = elements.map(visualBounds);
  const ref = target ?? union(boxes);
  const operations = elements.flatMap((el, i) => {
    const b = boxes[i]!;
    const dx =
      edge === "left"
        ? ref.x - b.x
        : edge === "right"
          ? ref.x + ref.cx - (b.x + b.cx)
          : edge === "center"
            ? ref.x + ref.cx / 2 - (b.x + b.cx / 2)
            : 0;
    const dy =
      edge === "top"
        ? ref.y - b.y
        : edge === "bottom"
          ? ref.y + ref.cy - (b.y + b.cy)
          : edge === "middle"
            ? ref.y + ref.cy / 2 - (b.y + b.cy / 2)
            : 0;
    return translate(el, Math.round(dx), Math.round(dy));
  });
  return space.operations(operations);
}

/** Makes the gaps between elements equal as they look on the slide. The first and the last element stay where they are. */
export function distribute(deck: Deck, ids: string[], axis: "horizontal" | "vertical"): Operation[] {
  if (ids.length < 3) return [];
  const h = axis === "horizontal";
  const space = slideSpace(deck, ids);
  const items = requireElements(space.deck, ids)
    .map((el) => ({ el, b: visualBounds(el) }))
    .sort((a, b) => (h ? a.b.x - b.b.x : a.b.y - b.b.y));
  const first = items[0]!.b;
  const last = items.at(-1)!.b;
  const span = h ? last.x + last.cx - first.x : last.y + last.cy - first.y;
  const total = items.reduce((n, { b }) => n + (h ? b.cx : b.cy), 0);
  const gap = (span - total) / (items.length - 1);
  let cursor = h ? first.x : first.y;
  const operations = items.flatMap(({ el, b }) => {
    const pos = Math.round(cursor);
    cursor += (h ? b.cx : b.cy) + gap;
    return h ? translate(el, pos - b.x, 0) : translate(el, 0, pos - b.y);
  });
  return space.operations(operations);
}

function union(rects: Rect[]): Rect {
  const x = Math.min(...rects.map((r) => r.x));
  const y = Math.min(...rects.map((r) => r.y));
  return { x, y, cx: Math.max(...rects.map((r) => r.x + r.cx)) - x, cy: Math.max(...rects.map((r) => r.y + r.cy)) - y };
}
