import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ShapeElement, Slide, SlideElement } from "./drawing-view.ts";
import { documentIds } from "./element-traits.ts";
import { createFrame, createParagraph, createTextBody, createTextBox, createTextRun, points } from "./factory.ts";
import { isSnapshot } from "./snapshot.ts";

const slots = new WeakMap<Slide, ShapeElement | null>();

/** 番号枠はスライド直下に1つ。検証済みの不変スライドだけ探索結果を再利用する。 */
export function pageNumberElement(slide: Slide): ShapeElement | undefined {
  const cached = slots.get(slide);
  if (cached !== undefined) return cached ?? undefined;
  const result = slide.elements.find((el): el is ShapeElement => el.type === "shape" && !!el.pageNumber);
  if (isSnapshot(slide)) slots.set(slide, result ?? null);
  return result;
}

export function isElementVisible(deck: Deck, element: SlideElement): boolean {
  return element.type !== "shape" || !element.pageNumber || (!!deck.pageNumbering?.enabled && element.pageNumber.visible);
}

function numberText(element: ShapeElement, value: number): ShapeElement["text"] {
  const body = element.text;
  if (!body) return body;
  const p = body.paragraphs[0]!;
  const text = String(value);
  if (body.paragraphs.length === 1 && p.inlines.length === 1 && p.inlines[0]?.type === "text" && p.inlines[0].text === text) return body;
  return { ...body, paragraphs: [{ ...p, inlines: [{ type: "text", text, style: p.inlines[0]?.style ?? p.endStyle }] }] };
}

/** 保存済みの表示値を現在の順序で解決する。通常要素の参照は保持する。 */
export function resolvePageNumbers(deck: Deck): Deck {
  let changed = false;
  const slides = deck.slides.map((slide, index) => {
    const slot = pageNumberElement(slide);
    if (!slot) return slide;
    const text = numberText(slot, (deck.pageNumbering?.start ?? 1) + index);
    if (text === slot.text) return slide;
    changed = true;
    return { ...slide, elements: slide.elements.map((el) => (el === slot ? { ...slot, text } : el)) };
  });
  return changed ? { ...deck, slides } : deck;
}

function createSlot(deck: Deck, slide: Slide, value: number, ids = documentIds(deck)): ShapeElement {
  let id = `${slide.id.slice(0, 80)}-page-number-${deck.slides.indexOf(slide)}`,
    suffix = 1;
  while (ids.has(id)) id = `${slide.id.slice(0, 80)}-page-number-${deck.slides.indexOf(slide)}-${suffix++}`;
  ids.add(id);
  const width = Math.min(points(72), deck.slideSize.cx - points(24));
  return createTextBox(
    id,
    createFrame(deck.slideSize.cx - width - points(12), deck.slideSize.cy - points(36), width, points(24)),
    createTextBody([createParagraph([createTextRun(String(value), { size: 1200 })], { align: "right" })], { wrap: false }),
    { name: "ページ番号", pageNumber: { visible: true } },
  );
}

/** 文書全体の設定。hideFirst は先頭だけを明示的に切り替え、他のスライドの指定は保持する。 */
export function setPageNumbering(deck: Deck, settings: { enabled: boolean; start?: number; hideFirst?: boolean }): Operation[] {
  const start = settings.start ?? deck.pageNumbering?.start ?? 1;
  if (!Number.isInteger(start) || start < 0 || start > 9999)
    throw new OperationError("page-number-start", "The starting number must be an integer between 0 and 9999.");
  const operations: Operation[] = [{ type: "setDeckProps", props: { pageNumbering: { enabled: settings.enabled, start } } }];
  let ids: Set<string> | undefined;
  for (const [index, slide] of deck.slides.entries()) {
    const slot = pageNumberElement(slide);
    if (!slot && settings.enabled) {
      ids ??= documentIds(deck);
      const element = createSlot(deck, slide, start + index, ids);
      if (index === 0 && settings.hideFirst !== undefined) element.pageNumber!.visible = !settings.hideFirst;
      operations.push({ type: "insertElement", slideId: slide.id, parentId: null, index: slide.elements.length, element });
    } else if (slot && index === 0 && settings.hideFirst !== undefined) {
      operations.push({ type: "setElementProps", elementId: slot.id, props: { pageNumber: { visible: !settings.hideFirst } } });
    }
  }
  return operations;
}

export function setSlideNumberVisibility(deck: Deck, slideId: string, visible: boolean): Operation[] {
  const slide = deck.slides.find((s) => s.id === slideId);
  if (!slide) throw new OperationError("not-found", "Slide not found.");
  const slot = pageNumberElement(slide);
  if (slot) return [{ type: "setElementProps", elementId: slot.id, props: { pageNumber: { visible } } }];
  const element = createSlot(deck, slide, (deck.pageNumbering?.start ?? 1) + deck.slides.indexOf(slide));
  element.pageNumber!.visible = visible;
  return [{ type: "insertElement", slideId, parentId: null, index: slide.elements.length, element }];
}

/** 編集・提案・Undo/Redoで共通の導出。新規スライド以外の番号枠は勝手に復活させない。 */
export function pageNumberOperations(before: Deck, after: Deck): Operation[] {
  if (!after.pageNumbering && !before.pageNumbering && !after.slides.some(pageNumberElement)) return [];
  const operations: Operation[] = [];
  const previous = new Set(before.slides.map((s) => s.id));
  let ids: Set<string> | undefined;
  for (const [index, slide] of after.slides.entries()) {
    const slot = pageNumberElement(slide);
    const value = (after.pageNumbering?.start ?? 1) + index;
    if (slot) {
      const text = numberText(slot, value);
      if (text !== slot.text) operations.push({ type: "setElementProps", elementId: slot.id, props: { text } });
    } else if (after.pageNumbering?.enabled && !previous.has(slide.id)) {
      ids ??= documentIds(after);
      operations.push({
        type: "insertElement",
        slideId: slide.id,
        parentId: null,
        index: slide.elements.length,
        element: createSlot(after, slide, value, ids),
      });
    }
  }
  return operations;
}
