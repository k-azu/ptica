import { locateElement } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, TableElement } from "../drawing-view.ts";
import { sameJson } from "../snapshot.ts";

function table(deck: Deck, id: string): TableElement | undefined {
  const element = locateElement(deck, id)?.element;
  return element?.type === "table" ? element : undefined;
}

/** The cells by ID, placed by the IDs of their first row and column, for the rows and columns that both tables have. */
function layout(table: TableElement, rows: Set<string>, columns: Set<string>) {
  return table.cells
    .map((c) => ({
      id: c.id,
      row: table.rows[c.row]!.id,
      column: table.columns[c.column]!.id,
      rowSpan: c.rowSpan,
      columnSpan: c.columnSpan,
    }))
    .filter((c) => rows.has(c.row) && columns.has(c.column))
    .sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
}

/** What changed in a table between the proposal's version and the latest one. */
function compare(before: TableElement, after: TableElement) {
  const ids = (items: readonly { id: string }[]) => items.map((item) => item.id);
  const shared = (a: readonly { id: string }[], b: readonly { id: string }[]) => new Set(ids(a).filter((id) => ids(b).includes(id)));
  const [rows, columns] = [shared(before.rows, after.rows), shared(before.columns, after.columns)];
  // Cells merged or split concurrently: the cell list changed shape where both tables have the same rows and columns.
  const reshaped = !sameJson(layout(before, rows, columns), layout(after, rows, columns));
  const axes = !sameJson(ids(before.rows), ids(after.rows)) || !sameJson(ids(before.columns), ids(after.columns));
  const later = new Map(after.cells.map((c) => [c.id, c]));
  const content = (cell: TableElement["cells"][number]) => ({ ...cell, row: 0, column: 0, rowSpan: 0, columnSpan: 0 });
  const entry = (item: object) => ({ ...item, height: 0, width: 0 });
  const entries = (a: readonly { id: string }[], b: readonly { id: string }[]) =>
    a.some((item) => {
      const other = b.find((x) => x.id === item.id);
      return other && !sameJson(entry(item), entry(other));
    });
  return {
    reshaped,
    /** Rows or columns were inserted or deleted, or cells merged or split. */
    grid: axes || reshaped,
    /** A cell, a row or a column has another value apart from its place and size. */
    content:
      before.cells.some((c) => later.has(c.id) && !sameJson(content(c), content(later.get(c.id)!))) ||
      entries(before.rows, after.rows) ||
      entries(before.columns, after.columns),
    /** The table moved, rotated or flipped. Its width and height follow from its columns and rows. */
    position: !sameJson({ ...before.frame, cx: 0, cy: 0 }, { ...after.frame, cx: 0, cy: 0 }),
    /** The value of a row or column apart from its ID, including its size. */
    axis: (axis: "row" | "column", id: string) =>
      !sameJson(
        (axis === "row" ? before.rows : before.columns).find((x) => x.id === id),
        (axis === "row" ? after.rows : after.columns).find((x) => x.id === id),
      ),
  };
}

function tableId(op: Operation): string | undefined {
  if (op.type === "setMetadata") return "elementId" in op.target ? op.target.elementId : undefined;
  return "elementId" in op ? op.elementId : undefined;
}

/**
 * Rules that conflict even when no target is changed on both sides.
 *
 * - A group's child list holds every descendant, so replacing it conflicts with any concurrent change to the group: to
 *   its properties, its descendants or the slide and parent it is in.
 * - Cells, rows and columns are positional, so an operation that names one of them, or reshapes the grid, conflicts with
 *   a concurrent change to the grid.
 */
export function conservativeRules(base: Deck, latest: Deck) {
  const group = (op: Operation) => {
    if (op.type !== "setElementProps" || !op.props.children) return undefined;
    const place = (deck: Deck) => {
      const found = locateElement(deck, op.elementId);
      return found && { element: found.element, slide: deck.slides[found.slideIndex]!.id, parent: found.parentId };
    };
    const [before, after] = [place(base), place(latest)];
    return before && after && !sameJson(before, after) ? `The group or its contents were changed concurrently: ${op.elementId}` : undefined;
  };
  const cache = new Map<string, ReturnType<typeof compare> | null>();
  const changes = (id: string) => {
    if (!cache.has(id)) {
      const [before, after] = [table(base, id), table(latest, id)];
      cache.set(id, before && after && !sameJson(before, after) ? compare(before, after) : null);
    }
    return cache.get(id) ?? undefined;
  };
  return (op: Operation): string | undefined => {
    const replaced = group(op);
    if (replaced) return replaced;
    const id = tableId(op);
    const changed = id === undefined ? undefined : changes(id);
    if (!changed) return undefined;
    const message = `Overlapping edits to table ${id}.`;
    switch (op.type) {
      case "setElementProps":
        // The cell list holds every cell, so replacing it would overwrite any concurrent change to the table.
        if (op.props.cells) return message;
        break;
      case "insertTableAxis":
      case "deleteTableAxis":
        if (changed.grid || changed.content || changed.position || (op.type === "deleteTableAxis" && changed.axis(op.axis, op.axisId)))
          return message;
        return undefined;
      case "setTableAxisSize":
        return changed.position ? message : undefined;
      case "setMetadata":
        if (op.target.kind !== "element") return changed.grid ? message : undefined;
        break;
      case "replaceText":
      case "formatText":
      case "setParagraphProps":
      case "setTextBodyProps":
        if (op.cellId !== undefined) return changed.grid ? message : undefined;
        break;
    }
    return changed.reshaped ? message : undefined;
  };
}
