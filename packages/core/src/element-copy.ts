import { OperationError } from "./apply.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { documentIds, isDetachable, mapElementReferences, mapElements, REFERENCE_KINDS, uniqueId, walkElements } from "./element-traits.ts";
import { copyJson } from "./snapshot.ts";
/**
 * Gives copied slides, the elements in them and the parts of copied tables IDs that no other ID in the document has
 * (documentIds). A later copy does not take the ID of a deleted one either: what still names that ID, such as the undo
 * of a change to it, must not reach the new copy.
 */
export function copier(deck: Deck, prefix = "") {
  const mapping = new Map<string, string>();
  const used = documentIds(deck);
  const suffix = Array.from({ length: 8 }, () => Math.floor(Math.random() * 36).toString(36)).join("");
  const id = (source: string) => {
    const base = `${prefix}${source}`.slice(0, 100);
    return uniqueId(used, (n) => `${base}-copy-${suffix}${n ? `-${n}` : ""}`);
  };
  const element = (source: SlideElement, dx = 0, dy = 0, detachPlaceholder = false): SlideElement => {
    const copy = copyJson(source);
    walkElements([copy], (next) => {
      const sourceId = next.id;
      next.id = id(sourceId);
      if (detachPlaceholder) {
        delete next.placeholder;
        if (next.type === "shape") {
          delete next.pageNumber;
          delete next.dateField;
        }
      }
      mapping.set(sourceId, next.id);
      next.frame.x += dx;
      next.frame.y += dy;
      if (next.type === "table") {
        next.cells = next.cells.map((c) => ({ ...c, id: id(c.id) }));
        next.rows = next.rows.map((r) => ({ ...r, id: id(r.id) }));
        next.columns = next.columns.map((c) => ({ ...c, id: id(c.id) }));
      }
    });
    return copy;
  };
  /**
   * Points the references of the copied elements at the copies of their targets. A reference whose target was not copied
   * is detached when its kind allows it, and kept otherwise. Without external references, a reference that can name any
   * element must have its target copied too.
   */
  const reconnect = (elements: readonly SlideElement[], allowExternalReferences = true): SlideElement[] =>
    mapElements(elements, (el) =>
      mapElementReferences(el, (reference) => {
        const target = mapping.get(reference.id);
        if (target) return target;
        if (isDetachable(reference)) return undefined;
        if (REFERENCE_KINDS[reference.kind].target === "any element" && !allowExternalReferences)
          throw new OperationError("external-element-reference", `Copy the custom element's referenced target as well: ${reference.id}`);
        return reference.id;
      }),
    );
  return { id, element, reconnect, mapping };
}
