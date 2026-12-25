// スライド一覧の判断。画面に依存しないので、どのUIのスライド一覧でも同じ動きになる。
import { applyOperation } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, MasterLayout } from "./drawing-view.ts";
import { linkCopies } from "./links.ts";
import { applyMasterLayout, isTitleLayout, resetMasterLayout } from "./masters.ts";
import { addSlide, duplicateSlide } from "./object-commands.ts";

/** スライド一覧の選択。activeは表示中のスライドの位置。anchorはShiftの範囲選択の基点。 */
export interface SlideSelection {
  selected: ReadonlySet<string>;
  anchor: string | undefined;
  active: number;
}

interface SlideSelectOptions {
  /** Ctrl/⌘。選択へ追加・解除する。 */
  toggle?: boolean;
  /** Shift。基点からの範囲を選ぶ。toggleと一緒なら今の選択へ加える。 */
  range?: boolean;
  /** 右クリックなど。選択済みのスライドでは選択を保つ。 */
  preserve?: boolean;
}

/** スライドを押したときの選択の変化。位置は一覧の範囲へ丸める。 */
export function nextSlideSelection(
  order: readonly string[],
  current: SlideSelection,
  index: number,
  options: SlideSelectOptions = {},
): SlideSelection {
  let active = Math.min(Math.max(index, 0), Math.max(order.length - 1, 0));
  const id = order[active];
  if (id === undefined) return { selected: new Set(), anchor: current.anchor, active };
  const selected = new Set(current.selected);
  let anchor = current.anchor;
  const anchorIndex = anchor === undefined ? -1 : order.indexOf(anchor);
  if (options.range) {
    const start = anchorIndex >= 0 ? anchorIndex : current.active;
    if (!options.toggle) selected.clear();
    for (const slide of order.slice(Math.min(start, active), Math.max(start, active) + 1)) selected.add(slide);
    if (anchorIndex < 0) anchor = order[start];
  } else if (options.toggle) {
    if (selected.has(id)) selected.delete(id);
    else selected.add(id);
    anchor = id;
    if (!selected.has(id)) {
      // 解除したスライドの代わりに、選択に残っているスライドを表示する。
      const shown = order[current.active];
      const next = shown !== undefined && selected.has(shown) ? shown : order.findLast((slide) => selected.has(slide));
      if (next !== undefined) active = order.indexOf(next);
    }
  } else if (!options.preserve || !selected.has(id)) {
    return { selected: new Set([id]), anchor: id, active };
  }
  return { selected, anchor, active };
}

/** Whether a layout holds one title and one text, and nothing else to fill in. */
function isTextLayout(layout: MasterLayout): boolean {
  const kinds = layout.elements.flatMap(({ placeholder }) =>
    placeholder && !["footer", "date", "slideNumber"].includes(placeholder.kind) ? [placeholder.kind] : [],
  );
  return !isTitleLayout(layout) && kinds.toSorted().join() === "body,title";
}

/**
 * The layout of a slide that is added after another one: the same, or after a title slide the first one of the same
 * master with a title and a text. The default layout of the document is for a slide without a layout, and for the first
 * slide.
 */
export function nextSlideLayout(deck: Deck, slideId: string | null): string | undefined {
  const id = deck.slides.find((slide) => slide.id === slideId)?.masterLayoutId;
  const layout = deck.masterLayouts?.find((layout) => layout.id === id);
  if (!layout) return deck.defaultMasterLayoutId;
  if (!isTitleLayout(layout)) return layout.id;
  const text = deck.masterLayouts!.find((other) => other.masterId === layout.masterId && isTextLayout(other));
  return text?.id ?? deck.defaultMasterLayoutId ?? layout.id;
}

/** Adds a slide right after another one, or at the end when there is none. */
export function addSlideAfter(deck: Deck, id: string, slideId: string | null, layoutId = nextSlideLayout(deck, slideId)): Operation[] {
  const index = deck.slides.findIndex((slide) => slide.id === slideId);
  return addSlide(deck, id, index < 0 ? deck.slides.length : index + 1, layoutId);
}

/** 挿入位置は移動前の一覧の境界。選択したページ同士の順序は保つ。 */
export function slideDropOrder(order: string[], ids: string[], slot: number): string[] {
  const selected = new Set(ids),
    moved = order.filter((id) => selected.has(id));
  const rest = order.filter((id) => !selected.has(id));
  const index = order.slice(0, slot).filter((id) => !selected.has(id)).length;
  return [...rest.slice(0, index), ...moved, ...rest.slice(index)];
}

export function moveSlides(deck: Deck, ids: string[], slot: number): Operation[] {
  const order = deck.slides.map((s) => s.id),
    selected = new Set(ids),
    moved = order.filter((id) => selected.has(id)),
    rest = order.filter((id) => !selected.has(id));
  let anchor = rest[order.slice(0, slot).filter((id) => !selected.has(id)).length];
  const operations: Operation[] = [];
  // 移動先の直前へ後ろから差し込み、選択していないページの操作を作らない。
  for (const id of moved.toReversed()) {
    const from = order.indexOf(id);
    order.splice(from, 1);
    const index = anchor === undefined ? order.length : order.indexOf(anchor);
    order.splice(index, 0, id);
    if (from !== index) operations.push({ type: "moveSlide", slideId: id, index });
    anchor = id;
  }
  return operations;
}

export function duplicateSlides(deck: Deck, ids: string[]): Operation[] {
  const selected = deck.slides.filter((s) => ids.includes(s.id));
  let index = deck.slides.findLastIndex((s) => ids.includes(s.id)) + 1;
  const operations: Operation[] = [];
  const copies = new Map<string, string>();
  for (const slide of selected) {
    for (const op of duplicateSlide(deck, slide.id)) {
      const next = op.type === "insertSlide" ? { ...op, index: index++ } : op;
      if (next.type === "insertSlide") copies.set(slide.id, next.slide.id);
      operations.push(next);
      deck = applyOperation(deck, next).deck;
    }
  }
  return linkCopies(operations, (id) => copies.get(id) ?? id);
}

/** 選択したスライドを1つ前・1つ後へ動かすときのmoveSlidesの挿入位置。 */
export function slideMoveTargets(deck: Deck, ids: readonly string[]): { previous: number; next: number } {
  const order = deck.slides.map((s) => s.id);
  const first = order.findIndex((id) => ids.includes(id)),
    last = order.findLastIndex((id) => ids.includes(id));
  return { previous: Math.max(0, first - 1), next: Math.min(order.length, last + 2) };
}

/** すべて非表示なら再表示し、1枚でも表示中ならすべて非表示にする。 */
export function allSlidesHidden(deck: Deck, ids: readonly string[]): boolean {
  return ids.every((id) => deck.slides.find((s) => s.id === id)?.hidden);
}

export function toggleSlidesHidden(deck: Deck, ids: readonly string[]): Operation[] {
  const hide = !allSlidesHidden(deck, ids);
  return ids.map((slideId) => ({ type: "setSlideProps", slideId, props: { hidden: hide || null } }));
}

export function canResetSlideLayouts(deck: Deck, ids: readonly string[]): boolean {
  return ids.length > 0 && ids.every((id) => !!deck.slides.find((s) => s.id === id)?.masterLayoutId);
}

/** Gives slides a layout. Those that have it already stay as they are, since a reset is a command of its own. */
export function setSlideLayouts(deck: Deck, ids: readonly string[], layoutId: string): Operation[] {
  const others = ids.filter((id) => deck.slides.find((slide) => slide.id === id)?.masterLayoutId !== layoutId);
  return forEachSlide(deck, others, (now, id) => applyMasterLayout(now, id, layoutId));
}

/** Resets the master layouts of several slides. */
export function resetSlideLayouts(deck: Deck, ids: readonly string[]): Operation[] {
  return forEachSlide(deck, ids, resetMasterLayout);
}

/**
 * Changes slides one after the other, each on the result of the previous ones, so that the new placeholder IDs stay
 * unique. The editor that commits the operations checks them with its own model, which may accept drawings that the core
 * model rejects, so this applies them without checking.
 */
function forEachSlide(deck: Deck, ids: readonly string[], change: (deck: Deck, id: string) => Operation[]): Operation[] {
  const operations: Operation[] = [];
  for (const id of ids)
    for (const op of change(deck, id)) {
      operations.push(op);
      deck = applyOperation(deck, op).deck;
    }
  return operations;
}
