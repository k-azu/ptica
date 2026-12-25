import { OperationError } from "@ptica/core/app-api";
import { applyOperation, type Deck, insertTemplateSlide, mapElementAssets, mapFillAssets, type Operation } from "@ptica/core/engine";

/**
 * Copies slides of source in their order there, sharing their images. prefix keeps the new ids apart from those of
 * images still in the undo history. ids must name slides of source, each once. Links between them stay.
 */
export function planSlideImport(deck: Deck, source: Deck, ids: string[], index: number, prefix: string) {
  const selected = new Set(ids);
  const slides = source.slides.filter((s) => selected.has(s.id));
  if (!slides.length || slides.length !== selected.size)
    throw new OperationError("invalid-target", `The slides to insert must be slides of the source, each once: ${ids.join(", ")}`);
  const operations: Operation[] = [],
    slideIds: string[] = [],
    assetIds: Record<string, string> = {},
    sourceAssets = new Map<string, string>();
  const copies = new Map(slides.map((slide, i) => [slide.id, `${prefix}s${i}`]));
  for (const [i, slide] of slides.entries()) {
    const id = copies.get(slide.id)!;
    const copy = insertTemplateSlide(deck, source, slide.id, id, index + i, copies);
    slideIds.push(id);
    const mapped = new Map<string, string>();
    for (const [copied, original] of Object.entries(copy.assetIds)) {
      let target = sourceAssets.get(original);
      if (!target) {
        target = `${prefix}a${sourceAssets.size}`;
        sourceAssets.set(original, target);
        assetIds[target] = original;
      }
      mapped.set(copied, target);
    }
    for (let op of copy.operations) {
      if (op.type === "insertAsset") {
        const assetId = mapped.get(op.asset.id)!;
        if (deck.assets.some((a) => a.id === assetId)) continue;
        op = { ...op, index: deck.assets.length, asset: { ...op.asset, id: assetId, uri: `asset:${assetId}` } };
      } else if (op.type === "insertElement") op = { ...op, element: mapElementAssets(op.element, (id) => mapped.get(id) ?? id) };
      else if (op.type === "insertSlide")
        op = { ...op, slide: { ...op.slide, background: mapFillAssets(op.slide.background, (id) => mapped.get(id) ?? id) } };
      operations.push(op);
      deck = applyOperation(deck, op).deck;
    }
  }
  return { operations, slideIds, assetIds };
}
