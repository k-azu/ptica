import type { Diagnostic } from "@ptica/core";
import { createParagraph, createShape, createTextBody, createTextRun, customElements, type SlideElement } from "@ptica/core/app-api";
import type { Deck as DrawingDeck } from "@ptica/core/drawing";

/**
 * A copy of the document with the custom elements of the given IDs replaced by boxes that name their extension, for an
 * export that has no way to draw them. The boxes look like the ones that PPTX import writes for content it cannot read.
 */
export function replaceWithUnsupported(
  deck: DrawingDeck,
  images: Readonly<Record<string, Uint8Array>>,
  ids: ReadonlySet<string>,
): { deck: DrawingDeck; images: Readonly<Record<string, Uint8Array>>; diagnostics: Diagnostic[] } {
  const next = structuredClone(deck);
  const replaced = new Map<string, SlideElement>();
  const diagnostics: Diagnostic[] = [];
  for (const element of customElements(next)) {
    if (!ids.has(element.id)) continue;
    const text = createTextBody([
      createParagraph([createTextRun(element.extension, { size: 1400, color: { kind: "rgb", value: "666666" } })]),
    ]);
    replaced.set(
      element.id,
      createShape(element.id, "rect", element.frame, {
        name: element.name,
        description: element.description,
        textBox: true,
        fill: { kind: "solid", color: { kind: "rgb", value: "F4F4F4" } },
        text,
      }),
    );
    diagnostics.push({
      severity: "warning",
      code: "custom-element-unsupported",
      message: `Exported the custom element ${element.id} of ${element.extension} as unsupported. It needs a static image, and this export was given no drawStaticImages to draw it.`,
      path: ["elements", element.id],
    });
  }
  const swap = (elements: SlideElement[]): SlideElement[] =>
    elements.map(
      (element) => replaced.get(element.id) ?? (element.type === "group" ? { ...element, children: swap(element.children) } : element),
    );
  for (const surface of [...next.slides, ...(next.masters ?? []), ...(next.masterLayouts ?? [])]) surface.elements = swap(surface.elements);
  return { deck: next, images, diagnostics };
}
