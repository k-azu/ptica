import { elementAssetIds, fillAssetIds, surfaceAssetIds } from "../asset-references.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, Paragraph } from "../drawing-view.ts";
import { elementIds } from "../element-traits.ts";
import { mapFlowLayout } from "../flow-layout.ts";
import type { Differences } from "./differences.ts";

function referencedIds(op: Operation): string[] {
  switch (op.type) {
    case "setMetadata":
      return op.target.kind === "deck"
        ? []
        : op.target.kind === "slide"
          ? [op.target.slideId]
          : op.target.kind === "section"
            ? [op.target.sectionId]
            : [op.target.elementId];
    case "insertSlide":
      return assetReferences(op);
    case "deleteSlide":
    case "moveSlide":
      return [op.slideId];
    case "setSlideProps": {
      const ids = [op.slideId, ...assetReferences(op)];
      if (op.props.layout)
        mapFlowLayout(op.props.layout, (id) => {
          ids.push(id);
          return id;
        });
      return ids;
    }
    case "insertElement":
      return [op.slideId, ...(op.parentId ? [op.parentId] : []), ...assetReferences(op)];
    case "moveElement":
      return [op.elementId, op.slideId, ...(op.parentId ? [op.parentId] : [])];
    case "setElementProps":
      return [op.elementId, ...assetReferences(op)];
    case "insertTableAxis":
    case "deleteTableAxis":
    case "setTableAxisSize":
    case "setCustomData":
    case "deleteElement":
    case "formatText":
    case "setTextBodyProps":
      return [op.elementId];
    case "setCustomFallback":
    case "setParagraphProps":
    case "replaceText":
      return [op.elementId, ...assetReferences(op)];
    case "setDeckProps":
      return assetReferences(op);
    case "insertAsset":
      return [];
    case "deleteAsset":
      return [op.assetId];
  }
}

/** The assets an operation makes the document refer to, including image fills, image bullets and SVG images. */
function assetReferences(op: Operation): string[] {
  const bullets = (paragraphs: readonly Paragraph[]) => paragraphs.flatMap((p) => (p.bullet.kind === "image" ? [p.bullet.assetId] : []));
  switch (op.type) {
    case "insertSlide":
      return surfaceAssetIds(op.slide);
    case "insertElement":
      return elementAssetIds(op.element);
    case "setElementProps": {
      const { assetId, vectorAssetId, fill, text, cells, children } = op.props;
      return [
        ...(assetId ? [assetId] : []),
        ...(vectorAssetId ? [vectorAssetId] : []),
        ...(fill ? fillAssetIds(fill) : []),
        ...bullets(text?.paragraphs ?? []),
        ...(cells ?? []).flatMap((cell) => [...fillAssetIds(cell.fill), ...bullets(cell.text.paragraphs)]),
        ...(children ?? []).flatMap(elementAssetIds),
      ];
    }
    case "setSlideProps":
      return op.props.background ? fillAssetIds(op.props.background) : [];
    case "setDeckProps":
      return [...(op.props.masters ?? []), ...(op.props.masterLayouts ?? [])].flatMap(surfaceAssetIds);
    case "setCustomFallback":
      return op.assetId ? [op.assetId] : [];
    case "setParagraphProps":
      return op.props.bullet?.kind === "image" ? [op.props.bullet.assetId] : [];
    case "replaceText":
      return bullets(op.paragraphs);
    default:
      return [];
  }
}

/**
 * The slides, elements and assets that an operation puts in the document. Putting back one that was deleted
 * concurrently would undo that deletion, as ungrouping does when it reinserts the children of a group.
 */
function insertedIds(op: Operation): string[] {
  switch (op.type) {
    case "insertElement":
      return elementIds(op.element);
    case "insertSlide":
      return [op.slide.id, ...op.slide.elements.flatMap(elementIds)];
    case "insertAsset":
      return [op.asset.id];
    case "setElementProps":
      return op.props.children?.flatMap(elementIds) ?? [];
    default:
      return [];
  }
}

/**
 * Refuses an operation that names or puts back a slide, an element or an asset deleted concurrently, or that starts to
 * use an asset whose value changed concurrently, since the proposal chose the image that the asset held before.
 */
export function references(differ: Differences) {
  return (op: Operation) => {
    const deleted = [...referencedIds(op), ...insertedIds(op)].find(differ.deleted);
    if (deleted !== undefined) return { code: "target-deleted" as const, message: `The target was deleted: ${deleted}` };
    const changed = assetReferences(op).find(differ.changedAsset);
    if (changed !== undefined) return { code: "concurrent-edit" as const, message: `The asset was changed concurrently: ${changed}` };
    return undefined;
  };
}

/** Whether a slide, a master or a master layout of the document uses the asset. */
export function usesAsset(deck: Deck, id: string): boolean {
  return [...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].some((surface) => surfaceAssetIds(surface).includes(id));
}
