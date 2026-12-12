import type { Deck, SlideElement } from "@ptica/core/engine";
import { elementTextBodies } from "@ptica/core/engine";

/** The language of the text that export generates for a document without text. */
export const DEFAULT_GENERATED_LANGUAGE = "ja-JP";

/**
 * The language of the text that export generates without a style of its own: chart text, speaker notes and the empty
 * placeholders of the generated masters and layouts. It is the most common lang among the document's text styles: the
 * style of every run and line break, and the end style of every paragraph, in the text of shapes, table cells and the
 * text slots of custom elements, including the children of groups. Slides are counted first, then masters, then
 * layouts. A tie goes to the language found first in that order. A document without text gets ja-JP.
 */
export function documentLanguage(deck: Pick<Deck, "slides" | "masters" | "masterLayouts">): string {
  const counts = new Map<string, number>();
  const count = (lang: string) => counts.set(lang, (counts.get(lang) ?? 0) + 1);
  const visit = (element: SlideElement): void => {
    for (const { body } of elementTextBodies(element))
      for (const paragraph of body.paragraphs) {
        for (const inline of paragraph.inlines) count(inline.style.lang);
        count(paragraph.endStyle.lang);
      }
    if (element.type === "group") element.children.forEach(visit);
  };
  for (const surface of [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])]) surface.elements.forEach(visit);
  // A Map iterates in insertion order, so a later language must have strictly more styles to win.
  let language = DEFAULT_GENERATED_LANGUAGE;
  let most = 0;
  for (const [lang, n] of counts)
    if (n > most) {
      language = lang;
      most = n;
    }
  return language;
}
