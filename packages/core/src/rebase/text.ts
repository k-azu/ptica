import type { Operation } from "../drawing-operations.ts";
import type { CommittedOperation, Conflict } from "../rebase.ts";
import { sameJson } from "../snapshot.ts";
import { fragmentLength, mapTextPosition } from "../text.ts";

export function textTarget(op: { elementId: string; cellId?: string | undefined; textSlot?: string | undefined }): string {
  if (op.textSlot !== undefined) return `${op.elementId}/slot/${op.textSlot}`;
  return op.cellId === undefined ? op.elementId : `${op.elementId}/${op.cellId}`;
}

interface Range {
  target: string;
  from: number;
  to: number;
  length: number;
  format: boolean;
  styleKeys: Set<string>;
}

function textRange(op: Operation): Range | undefined {
  if (op.type === "replaceText") {
    return {
      target: textTarget(op),
      from: op.from,
      to: op.to,
      length: fragmentLength(op.paragraphs),
      format: false,
      styleKeys: new Set(),
    };
  }
  if (op.type === "formatText") {
    return {
      target: textTarget(op),
      from: op.from,
      to: op.to,
      length: op.to - op.from,
      format: true,
      styleKeys: new Set(Object.keys(op.style)),
    };
  }
  return undefined;
}

function overlaps(a: Range, b: Range): boolean {
  if (Math.max(a.from, b.from) < Math.min(a.to, b.to)) return true;
  const inside = (pos: number, r: Range) => r.from < pos && pos < r.to;
  return (a.from === a.to && inside(a.from, b)) || (b.from === b.to && inside(b.from, a));
}

/**
 * Moves the range r to where it is after the change by. A range does not take in text inserted at either of its ends.
 * Between two insertions at the same position, tie says whether r goes before or after by.
 */
function mapRange(r: Range, by: Range, tie: "before" | "after"): Range {
  if (by.format) return r;
  const collapsed = r.from === r.to;
  return {
    ...r,
    from: mapTextPosition(r.from, by, collapsed && tie === "before" ? -1 : 1),
    to: mapTextPosition(r.to, by, collapsed && tie === "after" ? 1 : -1),
  };
}

/**
 * The concurrent edits of text ranges without those that were undone. An edit and the undo right after it on the same
 * text cancel out, even when the text changed otherwise later, so their ranges do not conflict with the proposal.
 */
export function remainingTextEdits(concurrent: readonly CommittedOperation[]): Operation[] {
  const edits = new Map<string, CommittedOperation[]>();
  for (const change of concurrent) {
    const { op } = change;
    if (op.type !== "replaceText" && op.type !== "formatText") continue;
    const stack = edits.get(textTarget(op)) ?? [];
    const last = stack.at(-1);
    if (last?.inverse.length === 1 && sameJson(last.inverse[0], op)) stack.pop();
    else stack.push(change);
    edits.set(textTarget(op), stack);
  }
  return [...edits.values()].flatMap((stack) => stack.map((c) => c.op));
}

/** Project each side through the other. Later operations in the proposal address the text after its earlier edits. */
export function textTransform(operations: readonly Operation[]) {
  const ranges = operations.map(textRange).filter((r) => r !== undefined);
  return (op: Operation, index: number): Operation | Conflict => {
    let range = textRange(op);
    if (!range || (op.type !== "replaceText" && op.type !== "formatText")) return op;
    for (const [i, other] of ranges.entries()) {
      if (range.target !== other.target) continue;
      if (overlaps(range, other)) {
        if (range.format && other.format) {
          const shared = [...range.styleKeys].filter((key) => other.styleKeys.has(key));
          if (!shared.length || range.from === range.to || other.from === other.to) continue;
          return {
            index,
            code: "concurrent-edit",
            message: `The same characters were formatted concurrently: ${range.target} (${shared.join(", ")})`,
          };
        }
        return { index, code: "text-overlap", message: `The same text range was changed concurrently: ${range.target}` };
      }
      ranges[i] = mapRange(other, range, "before");
      range = mapRange(range, other, "after");
    }
    return { ...op, from: range.from, to: range.to };
  };
}
