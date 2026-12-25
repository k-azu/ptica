import { type Changes, type Deck, fitTableRows, type Operation, type SlideElement, sameJson, slideTheme } from "@ptica/core/app-api";
import { deriveTextBoxLayout, isSlide, type Surface, surfaces } from "@ptica/core/engine";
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

/** Whether a text that did not change takes the same space in both documents: the themes that slides have are the same. */
function sameMeasures(before: Deck, after: Deck): boolean {
  const themes = ({ theme, strictFirstAndLastChars, slideSize, masters, masterLayouts }: Deck) => ({
    theme,
    strictFirstAndLastChars,
    slideSize,
    masters: masters?.map((master) => [master.id, master.theme]),
    layouts: masterLayouts?.map((layout) => [layout.id, layout.masterId]),
  });
  return sameJson(themes(before), themes(after));
}

/**
 * Settles the layout and the text boxes of the slides that changed, with the same measures for edits and proposals. With
 * the document before the change, a change that every slide can show, such as one of a layout, measures only the text that
 * changed with it.
 */
export function deriveTextLayout(
  deck: Deck,
  changes: Changes,
  options: Pick<RenderOptions, "document" | "fontMetrics"> & { previous?: Deck } = {},
): Operation[] {
  if (changes.scope === "order") return [];
  const sameThemes = !!options.previous && sameMeasures(options.previous, deck);
  if (sameThemes && changes.scope === "all") changes = { ...changes, scope: "deck" };
  const allSlides = changes.scope === "all";
  // A change of the position alone leaves the space that the text takes. Its width, its height and the text do not.
  if (options.previous && sameThemes) {
    const changed = new Set(changes.elements);
    const collect = (source: Deck) => {
      const found = new Map<string, SlideElement>();
      const visit = (elements: SlideElement[]) => {
        for (const el of elements) {
          if (changed.has(el.id)) found.set(el.id, el);
          if (el.type === "group") visit(el.children);
        }
      };
      for (const { id, elements } of surfaces(source)) if (changes.slides.includes(id)) visit(elements);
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
  // The boxes on a layout or a master keep their size until they change themselves.
  const all = (surface: Surface) => allSlides && isSlide(surface);
  const affected = surfaces(deck).filter((surface) => all(surface) || changes.slides.includes(surface.id));
  const themes = new Map(affected.map((surface) => [surface.id, { ...deck, theme: slideTheme(deck, surface) }]));
  const operations = deriveTextBoxLayout(deck, changes, (body, width, slideId) =>
    measureTextBody(themes.get(slideId!) ?? deck, body, width, options),
  );
  const changed = new Set(changes.elements);
  const visit = (elements: Deck["slides"][number]["elements"], inherited: boolean, measured: Deck): void => {
    for (const element of elements) {
      const follows = inherited || changed.has(element.id);
      if (element.type === "group") visit(element.children, follows, measured);
      else if (follows && element.type === "table")
        operations.push(...fitTableRows(deck, element.id, measureTableCellHeights(measured, element, options)));
    }
  };
  for (const surface of affected) visit(surface.elements, all(surface), themes.get(surface.id)!);
  return operations;
}
