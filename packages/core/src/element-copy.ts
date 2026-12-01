import { OperationError } from "./apply.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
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
  const reconnect = (elements: SlideElement[], allowExternalReferences = true): void => {
    for (const el of elements) {
      if (el.type === "group") {
        reconnect(el.children, allowExternalReferences);
        if (el.binding)
          el.binding.elements = Object.fromEntries(Object.entries(el.binding.elements).map(([role, id]) => [role, mapping.get(id) ?? id]));
      }
      if (el.type === "custom")
        el.references.elements = Object.fromEntries(
          Object.entries(el.references.elements).map(([key, id]) => {
            const target = mapping.get(id);
            if (!target && !allowExternalReferences)
              throw new OperationError("external-element-reference", `Copy the custom element's referenced target as well: ${id}`);
            return [key, target ?? id];
          }),
        );
      if (el.type === "shape" && el.attachedTo) {
        const imageId = mapping.get(el.attachedTo.elementId);
        if (imageId) el.attachedTo.elementId = imageId;
        else delete el.attachedTo;
      }
      if (el.type === "shape" && el.connections) {
        for (const end of ["start", "end"] as const) {
          const ref = el.connections[end];
          if (!ref) continue;
          const id = mapping.get(ref.elementId);
          if (id) ref.elementId = id;
          else delete el.connections[end];
        }
        if (!Object.keys(el.connections).length) delete el.connections;
      }
    }
  };
  return { id, element, reconnect, mapping };
}
