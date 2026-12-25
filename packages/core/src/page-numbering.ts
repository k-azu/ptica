import { OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, ShapeElement, Slide, SlideElement } from "./drawing-view.ts";
import { documentIds, uniqueId } from "./element-traits.ts";
import { createFrame, createParagraph, createTextBody, createTextBox, createTextRun, points } from "./factory.ts";
import { memoizeOnSnapshot } from "./snapshot.ts";
import { isSlide, type Surface } from "./surface.ts";

const slots = memoizeOnSnapshot((slide: Slide) => slide.elements.find((el): el is ShapeElement => el.type === "shape" && !!el.pageNumber));

/** The page number slot, at most one directly on the slide. The result is remembered for each frozen slide. */
export function pageNumberElement(slide: Slide): ShapeElement | undefined {
  return slots(slide);
}

/**
 * Whether an element shows on the slide, the layout or the master that holds it. A page number shows on slides only while
 * the document has page numbers. A layout and a master show the place of theirs at all times.
 */
export function isElementVisible(deck: Deck, surface: Surface, element: SlideElement): boolean {
  if (element.type !== "shape" || !element.pageNumber || !isSlide(surface)) return true;
  return !!deck.pageNumbering?.enabled && element.pageNumber.visible;
}

const placeholderNumber = memoizeOnSnapshot((element: ShapeElement): ShapeElement => ({ ...element, text: numberText(element, "‹#›") }));

/** The elements of a slide, a layout or a master as it shows them. A layout and a master have a sign for the page number. */
export function shownElements(deck: Deck, surface: Surface): SlideElement[] {
  if (isSlide(surface)) return surface.elements.filter((element) => isElementVisible(deck, surface, element));
  return surface.elements.map((element) => (element.type === "shape" && element.pageNumber ? placeholderNumber(element) : element));
}

function numberText(element: ShapeElement, value: number | string): ShapeElement["text"] {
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
  const base = `${slide.id.slice(0, 80)}-page-number-${deck.slides.indexOf(slide)}`;
  const id = uniqueId(ids, (n) => (n ? `${base}-${n}` : base));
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
