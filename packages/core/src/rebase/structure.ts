import type { Operation } from "../drawing-operations.ts";
import { elementIds } from "../element-traits.ts";
import type { CommittedOperation } from "../rebase.ts";
import { type Differences, shows } from "./differences.ts";
import { textTarget } from "./text.ts";

function element(op: Operation) {
  if ("elementId" in op) return op.elementId;
  if (op.type === "setMetadata" && "elementId" in op.target) return op.target.elementId;
  return undefined;
}

// A list owns the identities of its previous and new members. A move changes both parent lists.
function groupMembers({ op, inverse }: CommittedOperation) {
  if (op.type !== "setElementProps" || !op.props.children) return [];
  return [
    op.elementId,
    ...op.props.children.flatMap(elementIds),
    ...inverse.flatMap((inv) => (inv.type === "setElementProps" ? (inv.props.children?.flatMap(elementIds) ?? []) : [])),
  ];
}
function affected({ op, inverse }: CommittedOperation) {
  const id = element(op);
  const ids = id ? [id] : [];
  for (const item of [op, ...inverse]) {
    if ((item.type === "insertElement" || item.type === "moveElement") && item.parentId) ids.push(item.parentId);
    if (item.type === "insertElement") ids.push(...elementIds(item.element));
    if (item.type === "insertSlide") ids.push(...item.slide.elements.flatMap(elementIds));
  }
  return ids;
}

function axis(op: Operation) {
  return op.type === "insertTableAxis" || op.type === "deleteTableAxis" || op.type === "setTableAxisSize";
}
function tableOverlap(a: Operation, b: Operation): boolean {
  if (a.type === "setElementProps") {
    if (b.type === "setMetadata") {
      const t = b.target;
      return (
        (t.kind === "tableCell" && !!a.props.cells) ||
        (t.kind === "tableColumn" && !!a.props.columns) ||
        (t.kind === "tableRow" && !!a.props.rows)
      );
    }
    if (a.props.cells) return true;
    if (axis(b) && (a.props.frame || a.props.rows || a.props.columns)) return true;
  }
  if (!axis(a)) return false;
  if (axis(b)) return a.axisId === b.axisId || (a.type !== "setTableAxisSize" && b.type !== "setTableAxisSize");
  return a.type !== "setTableAxisSize" && ("cellId" in b || (b.type === "setMetadata" && b.target.kind !== "element"));
}

function textOverlap(a: Operation, b: Operation): boolean {
  if (b.type !== "replaceText" && b.type !== "formatText" && b.type !== "setParagraphProps" && b.type !== "setTextBodyProps") return false;
  if (a.type === "setElementProps") return !!a.props.text;
  return a.type === "setParagraphProps" && b.type === "replaceText" && textTarget(a) === textTarget(b);
}

function sections(op: Operation) {
  return op.type === "setDeckProps" && "sections" in op.props;
}
function sectionMetadata(op: Operation) {
  return op.type === "setMetadata" && op.target.kind === "section";
}

/**
 * Guard structural identities that a property comparison alone cannot protect. Only the concurrent operations that
 * still show in the latest version count, so an undone edit does not conflict.
 */
export function structure(log: readonly CommittedOperation[], differ: Differences) {
  const history = log.filter((c) => shows(c.op, differ));
  const replaced = new Set(history.flatMap(groupMembers));
  const edited = new Set(history.flatMap(affected));
  const moved = new Set<string>();
  const byElement = new Map<string, Operation[]>();
  const replacedSections = history.some((c) => sections(c.op));
  const editedSections = history.some((c) => sectionMetadata(c.op));
  for (const { op } of history) {
    if (op.type === "moveElement") moved.add(op.elementId);
    if (op.type === "moveSlide") moved.add(op.slideId);
    const id = element(op);
    if (id) {
      const ops = byElement.get(id) ?? [];
      ops.push(op);
      byElement.set(id, ops);
    }
  }
  return (change: CommittedOperation): string | undefined => {
    const { op } = change;
    if ((sections(op) && editedSections) || (sectionMetadata(op) && replacedSections))
      return "The sections containing the metadata were replaced.";
    // Grouping and ungrouping put an element in another parent by deleting and inserting it, without a move.
    if ((op.type === "moveElement" || op.type === "deleteElement") && (moved.has(op.elementId) || differ.relocated(op.elementId)))
      return `The element was moved concurrently: ${op.elementId}`;
    if ((op.type === "moveSlide" || op.type === "deleteSlide") && moved.has(op.slideId))
      return `The slide was moved concurrently: ${op.slideId}`;
    if ((replaced.size && affected(change).some((id) => replaced.has(id))) || groupMembers(change).some((id) => edited.has(id)))
      return "The group or its contents were replaced concurrently.";
    const id = element(op);
    if (!id) return;
    for (const other of byElement.get(id) ?? []) {
      if (tableOverlap(op, other) || tableOverlap(other, op)) return `Overlapping edits to table ${id}.`;
      if (textOverlap(op, other) || textOverlap(other, op)) return `Overlapping edits to text in ${id}.`;
    }
  };
}
