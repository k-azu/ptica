// Rebases a proposal, a list of operations written for an earlier version, onto the operations committed since.
// proposal-contract.integration.test.ts states what rebasing promises and marks where this file does not keep it yet.
//
// Changes made on both sides are not resolved automatically but returned as conflicts. A proposal needs approval, so
// the user sees the conflict and decides.

import { type ApplyResult, applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { elementIds } from "./element-traits.ts";
import { conservativeRules } from "./rebase/conservative.ts";
import { differences } from "./rebase/differences.ts";
import { checkWrites } from "./rebase/effects.ts";
import { placeConflict, placer } from "./rebase/order.ts";
import { references, usesAsset } from "./rebase/references.ts";
import { textTransform } from "./rebase/text.ts";
import { lostValue } from "./rebase/values.ts";
import { sameJson } from "./snapshot.ts";
import type { Diagnostic } from "./validate.ts";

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

/** errors reports an operation that cannot be applied even at the proposal's version, which no rebasing can fix. */
export type RebaseResult = { ok: true; operations: Operation[] } | { ok: false; conflicts: Conflict[]; errors: Diagnostic[] };

function rewind(current: Deck, history: CommittedOperation[]): Deck {
  let deck = current;
  for (let i = history.length - 1; i >= 0; i--) for (const op of history[i]!.inverse) deck = applyOperation(deck, op).deck;
  return deck;
}

/** The slides and elements whose place each operation of the proposal sets, by the index of the last one. */
function placedBy(proposal: readonly Operation[]) {
  const placed = new Map<string, number>();
  for (const [index, op] of proposal.entries()) {
    const ids =
      op.type === "moveElement" || op.type === "deleteElement"
        ? [op.elementId]
        : op.type === "moveSlide" || op.type === "deleteSlide"
          ? [op.slideId]
          : op.type === "insertElement"
            ? [...(op.parentId ? [op.parentId] : [op.slideId]), ...elementIds(op.element)]
            : op.type === "insertSlide"
              ? [op.slide.id, ...op.slide.elements.flatMap(elementIds)]
              : op.type === "setElementProps" && op.props.children
                ? [op.elementId, ...op.props.children.flatMap(elementIds)]
                : [];
    for (const id of ids) placed.set(id, index);
  }
  return placed;
}

/**
 * Throws an OperationError when the concurrent operations cannot be undone on the current document, which means they
 * are not its history.
 *
 * Every decision compares values: those of the proposal's version, recovered by undoing the concurrent operations, of
 * the latest version, and of the documents that the proposal makes from each. The concurrent operations only tell
 * where text was edited, since values cannot say that, so two histories that end in the same document are rebased
 * alike.
 *
 * Replay each prefix on two immutable documents. The original operation advances the author's version.
 * Its transformed counterpart advances the current version only if it preserves concurrent changes.
 * Collect independent write conflicts while both paths are defined. Stop if a missing target
 * or an ambiguous transform prevents the following operations from being interpreted. Halfway through the proposal
 * an earlier operation can make the two versions agree, so every value of the final documents is checked as well.
 */
export function rebase(proposal: Operation[], concurrent: CommittedOperation[], current: Deck): RebaseResult {
  if (!concurrent.length || !proposal.length) return { ok: true, operations: [...proposal] };
  const conflicts: Conflict[] = [];
  const reject = (index: number, message: string, code: Conflict["code"] = "concurrent-edit"): RebaseResult => ({
    ok: false,
    conflicts: [...conflicts, { index, code, message }],
    errors: [],
  });
  let start: Deck;
  try {
    start = rewind(current, concurrent);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    throw new OperationError("invalid-history", `The concurrent operations cannot be undone on the current document: ${error.message}`);
  }
  if (sameJson(start, current)) return { ok: true, operations: [...proposal] };
  // The proposal is wrong by itself, whatever changed since, so this comes before any conflict. Report it as the editor
  // reports an invalid edit, and do not let an operation act on a target created concurrently with the same ID.
  const intended: ApplyResult[] = [];
  let base = start;
  for (const [index, original] of proposal.entries()) {
    try {
      intended.push(applyOperation(base, original));
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return {
        ok: false,
        conflicts: [],
        errors: [{ severity: "error", code: error.code, message: error.message, path: ["operations", index] }],
      };
    }
    base = intended[index]!.deck;
  }
  const checkReferences = references(differences(start, current));
  const checkConservative = conservativeRules(start, current);
  const transform = textTransform(start, current, concurrent);
  const place = placer(start, current);
  const operations: Operation[] = [];
  const agreements: { index: number; holds: (deck: Deck) => boolean }[] = [];
  const departures = new Map<string, number>();
  const applied: ApplyResult[] = [];
  base = start;
  let latest = current;
  for (const [index, original] of proposal.entries()) {
    const dependency = checkReferences(original);
    if (dependency) return reject(index, dependency.message, dependency.code);
    const conservative = checkConservative(original);
    if (conservative) return reject(index, conservative);
    const mapped = transform(original, index);
    if ("code" in mapped) return { ok: false, conflicts: [...conflicts, mapped], errors: [] };
    const op = place(mapped, base, latest);
    if (op.type === "deleteAsset" && usesAsset(latest, op.assetId) && !usesAsset(base, op.assetId))
      return reject(index, `The asset to delete was used concurrently: ${op.assetId}`);
    try {
      const result = applyOperation(latest, op);
      applied.push(result);
      const undo = result.inverse[0];
      if ((undo?.type === "insertElement" || undo?.type === "moveElement") && undo.parentId) departures.set(undo.parentId, index);
      const written = checkWrites(original, intended[index]!.inverse, result.inverse);
      if (typeof written === "string") conflicts.push({ index, code: "concurrent-edit", message: written });
      else if (written) agreements.push({ index, holds: written });
      operations.push(op);
      base = intended[index]!.deck;
      latest = result.deck;
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return reject(index, `The concurrent changes prevent this edit: ${error.message}`);
    }
  }
  const misplaced = placeConflict(start, current, base, latest);
  if (misplaced) {
    const placed = placedBy(proposal);
    const index = Math.max(0, ...misplaced.ids.map((id) => placed.get(id) ?? 0));
    conflicts.push({ index, code: "concurrent-edit", message: misplaced.message });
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
  // The checks above compare documents halfway through the proposal. Check every value of the final ones as well.
  const lost = conflicts.length ? undefined : lostValue(start, current, base, latest);
  if (lost) {
    const { id, name } = lost;
    const touches = (changes: ApplyResult["changes"]) =>
      id === "deck" || id.startsWith("asset:") || id.startsWith("section:")
        ? changes.deck
        : changes.slides.includes(id) || changes.elements.includes(id);
    const index = intended.findLastIndex((result, i) => touches(result.changes) || touches(applied[i]!.changes));
    const message =
      name === "place" ? `The element was moved concurrently: ${id}` : `Changed concurrently: ${name === "exists" ? id : `${id}.${name}`}`;
    conflicts.push({ index: index < 0 ? proposal.length - 1 : index, code: "concurrent-edit", message });
  }
  if (conflicts.length) return { ok: false, conflicts: conflicts.sort((a, b) => a.index - b.index), errors: [] };
  return { ok: true, operations };
}
