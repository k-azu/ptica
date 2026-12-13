import { elementAssetIds, fillAssetIds, surfaceAssetIds } from "../asset-references.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Paragraph } from "../drawing-view.ts";
import { elementIds } from "../element-traits.ts";
import { mapFlowLayout } from "../flow-layout.ts";
import type { CommittedOperation } from "../rebase.ts";

function recordDeletions(c: CommittedOperation, ids: Set<string>) {
  for (const inv of c.inverse) {
    if (c.op.type === "deleteElement" && inv.type === "insertElement") {
      for (const id of elementIds(inv.element)) ids.add(id);
    }
    if (c.op.type === "deleteSlide" && inv.type === "insertSlide") {
      ids.add(inv.slide.id);
      for (const id of inv.slide.elements.flatMap(elementIds)) ids.add(id);
    }
    if (c.op.type === "deleteAsset" && inv.type === "insertAsset") ids.add(inv.asset.id);
  }
}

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

export function references(history: readonly CommittedOperation[]) {
  const deleted = new Set<string>();
  const used = new Set<string>();
  for (const change of history) {
    recordDeletions(change, deleted);
    for (const id of assetReferences(change.op)) used.add(id);
  }
  return (op: Operation) => {
    if (deleted.size) {
      const id = referencedIds(op).find((id) => deleted.has(id));
      if (id !== undefined) return { code: "target-deleted" as const, message: `The target was deleted: ${id}` };
    }
    if (op.type === "deleteAsset" && used.has(op.assetId))
      return { code: "concurrent-edit" as const, message: `The asset to delete was used concurrently: ${op.assetId}` };
    return undefined;
  };
}
