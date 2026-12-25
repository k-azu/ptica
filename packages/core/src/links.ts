// The links of text: a URL, or a slide of the document by its ID, which stays with the slide wherever it moves. Nothing
// checks that the slide exists, so that a slide which comes back with undo has its links again. A link to a slide that is
// gone does nothing.
import type { Operation } from "./drawing-operations.ts";
import type { SlideElement, TextBody } from "./drawing-view.ts";
import { mapElements, mapElementTextBodies } from "./element-traits.ts";
import { inlineLength, sameLink, type TextLink } from "./text.ts";

/**
 * Points the links to slides at the slides that `target` names, as for slides that were copied together. A link for which
 * it gives undefined goes. The text stays.
 */
export function mapSlideLinks(elements: readonly SlideElement[], target: (slideId: string) => string | undefined): SlideElement[] {
  const mapBody = (body: TextBody): TextBody => {
    let changed = false;
    const paragraphs = body.paragraphs.map((paragraph) => ({
      ...paragraph,
      inlines: paragraph.inlines.map((inline) => {
        if (inline.type !== "text" || !inline.style.link || "url" in inline.style.link) return inline;
        const slideId = target(inline.style.link.slideId);
        if (slideId === inline.style.link.slideId) return inline;
        changed = true;
        const { link: _link, ...style } = inline.style;
        return { ...inline, style: slideId === undefined ? style : { ...style, link: { slideId } } };
      }),
    }));
    return changed ? { ...body, paragraphs } : body;
  };
  return mapElements(elements, (element) => mapElementTextBodies(element, mapBody));
}

/** mapSlideLinks for the elements that the operations insert. */
export const linkCopies = (operations: readonly Operation[], target: (slideId: string) => string | undefined): Operation[] =>
  operations.map((op) => {
    if (op.type === "insertSlide") return { ...op, slide: { ...op.slide, elements: mapSlideLinks(op.slide.elements, target) } };
    return op.type === "insertElement" ? { ...op, element: mapSlideLinks([op.element], target)[0]! } : op;
  });

interface LinkRange {
  readonly link: TextLink;
  readonly from: number;
  readonly to: number;
}

/** The whole link that a position in the text is in or beside, or undefined where there is none. */
export function linkAt(body: TextBody, position: number): LinkRange | undefined {
  const ranges: LinkRange[] = [];
  let start = 0;
  for (const { inlines } of body.paragraphs) {
    // A link goes on through runs of different formats.
    let last: LinkRange | undefined;
    for (const inline of inlines) {
      const to = start + inlineLength(inline);
      const link = inline.type === "text" ? inline.style.link : undefined;
      if (last && sameLink(link, last.link)) ranges.pop();
      last = link && { link, from: last && sameLink(link, last.link) ? last.from : start, to };
      if (last) ranges.push(last);
      start = to;
    }
    start++;
  }
  return ranges.find(({ from, to }) => from <= position && position <= to);
}
