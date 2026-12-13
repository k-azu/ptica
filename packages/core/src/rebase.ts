// Rebases a proposal, a list of operations written for an earlier version, onto the operations committed since.
// proposal-contract.integration.test.ts states what rebasing promises and marks where this file does not keep it yet.
//
// Changes made on both sides are not resolved automatically but returned as conflicts. A proposal needs approval, so
// the user sees the conflict and decides.

import { type ApplyResult, applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { checkWrites } from "./rebase/effects.ts";
import { place } from "./rebase/order.ts";
import { references } from "./rebase/references.ts";
import { structure } from "./rebase/structure.ts";
import { textTransform } from "./rebase/text.ts";
import { sameJson } from "./snapshot.ts";

export interface CommittedOperation {
  op: Operation;
  inverse: Operation[];
}

export interface Conflict {
  /** Zero-based operation index in the submitted proposal. */
  index: number;
  code: "target-deleted" | "concurrent-edit" | "text-overlap";
  message: string;
}

export type RebaseResult = { ok: true; operations: Operation[] } | { ok: false; conflicts: Conflict[] };

function rewind(current: Deck, history: CommittedOperation[]): Deck {
  let deck = current;
  for (let i = history.length - 1; i >= 0; i--) for (const op of history[i]!.inverse) deck = applyOperation(deck, op).deck;
  return deck;
}

/**
 * Throws an OperationError when the concurrent operations cannot be undone on the current document, which means they
 * are not its history.
 *
 * Replay each prefix on two immutable documents. The original operation advances the author's version.
 * Its transformed counterpart advances the current version only if it preserves concurrent changes.
 * Collect independent write conflicts while both paths are defined. Stop if a missing target
 * or an ambiguous transform prevents the following operations from being interpreted.
 */
export function rebase(proposal: Operation[], concurrent: CommittedOperation[], current: Deck): RebaseResult {
  if (!concurrent.length || !proposal.length) return { ok: true, operations: [...proposal] };
  const conflicts: Conflict[] = [];
  const reject = (index: number, message: string, code: Conflict["code"] = "concurrent-edit"): RebaseResult => ({
    ok: false,
    conflicts: [...conflicts, { index, code, message }],
  });
  let base: Deck;
  try {
    base = rewind(current, concurrent);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    throw new OperationError("invalid-history", `The concurrent operations cannot be undone on the current document: ${error.message}`);
  }
  if (sameJson(base, current)) return { ok: true, operations: [...proposal] };
  const checkReferences = references(concurrent);
  const checkStructure = structure(concurrent);
  const transform = textTransform(concurrent.map((c) => c.op));
  const operations: Operation[] = [];
  const agreements: { index: number; holds: (deck: Deck) => boolean }[] = [];
  const departures = new Map<string, number>();
  let latest = current;
  for (const [index, original] of proposal.entries()) {
    const dependency = checkReferences(original);
    if (dependency) return reject(index, dependency.message, dependency.code);
    const mapped = transform(original, index);
    if ("code" in mapped) return { ok: false, conflicts: [...conflicts, mapped] };
    const op = place(mapped, base, latest);
    let intended: ApplyResult;
    try {
      intended = applyOperation(base, original);
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      // Do not let an invalid operation acquire a newly created target in the current document.
      return reject(index, `The edit cannot be applied at its base version: ${error.message}`);
    }
    try {
      const applied = applyOperation(latest, op);
      const overlap = checkStructure({ op, inverse: applied.inverse });
      if (overlap) return reject(index, overlap);
      const undo = applied.inverse[0];
      if ((undo?.type === "insertElement" || undo?.type === "moveElement") && undo.parentId) departures.set(undo.parentId, index);
      const result = checkWrites(original, intended.inverse, applied.inverse);
      if (typeof result === "string") conflicts.push({ index, code: "concurrent-edit", message: result });
      else if (result) agreements.push({ index, holds: result });
      operations.push(op);
      base = intended.deck;
      latest = applied.deck;
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return reject(index, `The concurrent changes prevent this edit: ${error.message}`);
    }
  }
  // Two valid edits can remove different children and together empty a group. A later operation
  // may refill or remove the group, so check the final documents, not an intermediate snapshot.
  for (const [id, index] of departures) {
    const group = locateElement(latest, id)?.element;
    if (group?.type !== "group" || group.children.length) continue;
    const intended = locateElement(base, id)?.element;
    if (intended?.type === "group" && intended.children.length)
      conflicts.push({ index, code: "concurrent-edit", message: `The combined edits would leave an empty group: ${id}` });
  }
  for (const { index, holds } of agreements) {
    if (!holds(latest)) conflicts.push({ index, code: "concurrent-edit", message: "A later edit would overwrite a concurrent change." });
  }
  if (conflicts.length) return { ok: false, conflicts: conflicts.sort((a, b) => a.index - b.index) };
  return { ok: true, operations };
}
