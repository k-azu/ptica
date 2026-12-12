import { type Changes, type Deck, fitTableRows, type Operation, type SlideElement, slideTheme } from "@ptica/core/app-api";
import { deriveTextBoxLayout } from "@ptica/core/engine";
import type { RenderOptions } from "./render.ts";
import { measureTableCellHeights } from "./table-measure.ts";
import { measureTextBody } from "./text-measure.ts";

/** PPTX取り込み時に表の最小行高を確定する。返した操作を保存前にEditorへ適用する。通常読込では呼ばない。 */
export async function prepareImportedTables(
  deck: Deck,
  options: Pick<RenderOptions, "document" | "fontMetrics"> = {},
): Promise<Operation[]> {
  const doc = options.document ?? document;
  const tables: { measured: Deck; table: Extract<SlideElement, { type: "table" }> }[] = [];
  const visit = (elements: SlideElement[], measured: Deck): void => {
    for (const el of elements) {
      if (el.type === "group") visit(el.children, measured);
      else if (el.type === "table") tables.push({ measured, table: el });
    }
  };
  for (const slide of deck.slides) visit(slide.elements, { ...deck, theme: slideTheme(deck, slide) });
  if (!tables.length) return [];
  const measure = () =>
    tables.flatMap(({ measured, table }) =>
      fitTableRows(deck, table.id, measureTableCellHeights(measured, table, { ...options, document: doc })),
    );
  // 未表示のセルのフォント読込も開始し、読込後の寸法を採用する。
  const initial = measure();
  if (doc.fonts?.status !== "loading") return initial;
  await doc.fonts.ready;
  return measure();
}

/** 入力と提案で同じ計測を使い、変わったスライドの配置と文字枠を確定する。 */
export function deriveTextLayout(
  deck: Deck,
  changes: Changes,
  options: Pick<RenderOptions, "document" | "fontMetrics"> & { previous?: Deck } = {},
): Operation[] {
  if (changes.orderOnly) return [];
  const allSlides = changes.deck && changes.allSlides !== false;
  // 不変文書の位置だけの変更では文字の必要寸法は変わらない。幅・高さ・本文・テーマが変われば再計測する。
  if (
    !allSlides &&
    options.previous?.theme === deck.theme &&
    options.previous?.masters === deck.masters &&
    options.previous?.masterLayouts === deck.masterLayouts
  ) {
    const changed = new Set(changes.elements);
    const collect = (source: Deck) => {
      const found = new Map<string, SlideElement>();
      const visit = (elements: SlideElement[]) => {
        for (const el of elements) {
          if (changed.has(el.id)) found.set(el.id, el);
          if (el.type === "group") visit(el.children);
        }
      };
      for (const slide of source.slides) if (changes.slides.includes(slide.id)) visit(slide.elements);
      return found;
    };
    const previous = collect(options.previous),
      current = collect(deck);
    const unchanged = new Set<string>();
    for (const id of changes.elements) {
      const before = previous.get(id);
      const el = current.get(id);
      if (
        before &&
        el &&
        before.type === el.type &&
        before.frame.cx === el.frame.cx &&
        before.frame.cy === el.frame.cy &&
        Object.keys(el).every((key) => key === "frame" || before[key as keyof typeof before] === el[key as keyof typeof el])
      )
        unchanged.add(id);
    }
    changes = { ...changes, elements: changes.elements.filter((id) => !unchanged.has(id)) };
  }
  const affectedSlides = deck.slides.filter((slide) => allSlides || changes.slides.includes(slide.id));
  const themes = new Map(affectedSlides.map((slide) => [slide.id, { ...deck, theme: slideTheme(deck, slide) }]));
  const operations = deriveTextBoxLayout(deck, changes, (body, width, slideId) =>
    measureTextBody(themes.get(slideId!) ?? deck, body, width, options),
  );
  const changed = new Set(changes.elements);
  const visit = (elements: Deck["slides"][number]["elements"], inherited: boolean, measured: Deck): void => {
    for (const element of elements) {
      const affected = inherited || changed.has(element.id);
      if (element.type === "group") visit(element.children, affected, measured);
      else if (affected && element.type === "table")
        operations.push(...fitTableRows(deck, element.id, measureTableCellHeights(measured, element, options)));
    }
  };
  for (const slide of affectedSlides) visit(slide.elements, allSlides, themes.get(slide.id)!);
  return operations;
}
