import { OperationError } from "./apply.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { isDetachable, mapElementReferences, mapElements, REFERENCE_KINDS } from "./element-traits.ts";
import { copyJson } from "./snapshot.ts";
/** 複製したスライド・入れ子の要素・表セルには、文書全体で衝突しないIDを振る。 */
export function copier(deck: Deck, prefix = "") {
  const mapping = new Map<string, string>();
  const used = new Set<string>();
  const visit = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    if ("id" in value && typeof value.id === "string") used.add(value.id);
    for (const [key, child] of Object.entries(value)) if (key !== "metadata") visit(child);
  };
  visit(deck);
  const id = (base: string) => {
    base = `${prefix}${base}`.slice(0, 100);
    let n = 1;
    while (used.has(`${base}-copy-${n}`)) n++;
    const next = `${base}-copy-${n}`;
    used.add(next);
    return next;
  };
  const element = (source: SlideElement, dx = 0, dy = 0, detachPlaceholder = false): SlideElement => {
    const next = copyJson(source);
    next.id = id(source.id);
    if (detachPlaceholder) {
      delete next.placeholder;
      if (next.type === "shape") {
        delete next.pageNumber;
        delete next.dateField;
      }
    }
    mapping.set(source.id, next.id);
    next.frame.x += dx;
    next.frame.y += dy;
    if (next.type === "group") next.children = next.children.map((c) => element(c, dx, dy, detachPlaceholder));
    if (next.type === "table") {
      next.cells = next.cells.map((c) => ({ ...c, id: id(c.id) }));
      next.rows = next.rows.map((r) => ({ ...r, id: id(r.id) }));
      next.columns = next.columns.map((c) => ({ ...c, id: id(c.id) }));
    }
    return next;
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
