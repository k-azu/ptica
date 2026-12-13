// Rebases a proposal, a list of operations written for an earlier version, onto the latest version.
// proposal-contract.integration.test.ts states what rebasing promises.
//
// One rule decides: a proposal conflicts when it changes a target that was changed concurrently, unless both made it
// the same. rebase/targets.ts lists the targets: elements, slides, settings of the deck, assets, sections and the
// order of each list of siblings. Moving an element or a slide among its siblings changes it. Only values decide. The concurrent operations are undone to recover the proposal's
// version and are not read otherwise, so two histories that end in the same document rebase a proposal alike.
//
// A conflict is not resolved. The proposal is not accepted, and its author makes a new one from the latest version.

import { type ApplyResult, applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { place } from "./rebase/place.ts";
import { changed, dependencies, describe, differs, type Index, index, same, sameOrder, samePlace, type Target } from "./rebase/targets.ts";
import { sameJson } from "./snapshot.ts";
import type { Diagnostic } from "./validate.ts";

/** An operation committed to the document, with the operations that undo it. */
export interface CommittedOperation {
  op: Operation;
  inverse: Operation[];
}

export interface Conflict {
  /** Zero-based index of the operation in the proposal that changes the target. */
  index: number;
  /** target-deleted when the target was deleted concurrently. */
  code: "target-deleted" | "concurrent-edit";
  /** The target that both changed, such as element:title, slide:s1, deck:theme or order:s1. */
  target: string;
  message: string;
}

/** errors reports an operation that cannot be applied even at the proposal's version, which no rebasing can fix. */
export type RebaseResult = { ok: true; operations: Operation[] } | { ok: false; conflicts: Conflict[]; errors: Diagnostic[] };

function rewind(current: Deck, history: readonly CommittedOperation[]): Deck {
  let deck = current;
  for (let i = history.length - 1; i >= 0; i--) for (const op of history[i]!.inverse) deck = applyOperation(deck, op).deck;
  return deck;
}

/** Whether a deletion's target is already gone, because both deleted it. */
function gone(op: Operation, deck: Deck): boolean {
  if (op.type === "deleteElement") return !locateElement(deck, op.elementId);
  if (op.type === "deleteSlide") return !deck.slides.some((slide) => slide.id === op.slideId);
  if (op.type === "deleteAsset") return !deck.assets.some((asset) => asset.id === op.assetId);
  return false;
}

const sentence = (text: string) => text[0]!.toUpperCase() + text.slice(1);

/**
 * Throws an OperationError when the concurrent operations cannot be undone on the current document, which means they
 * are not its history.
 */
export function rebase(proposal: Operation[], concurrent: CommittedOperation[], current: Deck): RebaseResult {
  if (!concurrent.length || !proposal.length) return { ok: true, operations: [...proposal] };
  let start: Deck;
  try {
    start = rewind(current, concurrent);
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    throw new OperationError("invalid-history", `The concurrent operations cannot be undone on the current document: ${error.message}`);
  }
  if (sameJson(start, current)) return { ok: true, operations: [...proposal] };
  // The proposal is wrong by itself, whatever changed since, so this comes before any conflict.
  const steps: ApplyResult[] = [];
  for (const [i, op] of proposal.entries()) {
    try {
      steps.push(applyOperation(steps.at(-1)?.deck ?? start, op));
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return {
        ok: false,
        conflicts: [],
        errors: [{ severity: "error", code: error.code, message: error.message, path: ["operations", i] }],
      };
    }
  }
  const [b, l, p] = [index(start), index(current), index(steps.at(-1)!.deck)];
  const proposed = [b, ...steps.map((step, i) => (i === steps.length - 1 ? p : index(step.deck)))];
  const human = changed(b, l);
  const own = changed(b, p);
  // The operation that last changed a target in the proposal.
  const changedBy = (target: Target) => {
    for (let i = steps.length; i > 0; i--) if (differs(target, proposed[i - 1]!, proposed[i]!)) return i - 1;
    return steps.length - 1;
  };
  const deleted = (target: Target) => !l.holders.has(target) && !target.startsWith("order:");
  const conflict = (target: Target, at: number, message: string): Conflict => ({
    index: at,
    code: deleted(target) ? "target-deleted" : "concurrent-edit",
    target,
    message,
  });
  const agree = (target: Target, x: Index, y: Index) => (target.startsWith("order:") ? sameOrder(target, b, x, y) : same(target, x, y));
  // Both sides made a target alike when it has the same value, and the same place among the siblings both have.
  const both = [...own].filter((target) => human.has(target) && !(agree(target, l, p) && samePlace(target, l, p)));
  if (both.length) {
    const conflicts = both.map((target) =>
      conflict(target, changedBy(target), `${sentence(describe(target, b))} was ${deleted(target) ? "deleted" : "changed"} concurrently.`),
    );
    return { ok: false, conflicts: conflicts.sort((x, y) => x.index - y.index), errors: [] };
  }
  // What the proposal changes stays in a group or slide and shows assets, which a person may have deleted.
  for (const target of own) {
    const missing = dependencies(target, p).find((needed) => b.holders.has(needed) && !l.holders.has(needed));
    if (missing)
      return {
        ok: false,
        conflicts: [conflict(missing, changedBy(target), `${sentence(describe(missing, b))} was deleted concurrently.`)],
        errors: [],
      };
  }
  // Apply the operations to the latest version. Only the place of an insertion or a move among siblings changes.
  const operations: Operation[] = [];
  const merged: Deck[] = [];
  let latest = current;
  for (const [i, op] of proposal.entries()) {
    const mapped = place(op, steps[i]!.deck, latest);
    if (!gone(mapped, latest)) {
      try {
        latest = applyOperation(latest, mapped).deck;
        operations.push(mapped);
      } catch (error) {
        if (!(error instanceof OperationError)) throw error;
        return {
          ok: false,
          conflicts: [
            {
              index: i,
              code: error.code === "not-found" ? "target-deleted" : "concurrent-edit",
              target: "",
              message: `The concurrent changes prevent this edit: ${error.message}`,
            },
          ],
          errors: [],
        };
      }
    }
    merged.push(latest);
  }
  // The merged document must have each side's changes: an operation can also change targets it does not name, such as
  // the flow layout of a slide.
  const m = index(latest);
  for (const target of new Set([...human, ...own])) {
    const ok = own.has(target) && !human.has(target) ? agree(target, m, p) : agree(target, m, l);
    if (ok) continue;
    const at = own.has(target) ? changedBy(target) : merged.findIndex((deck) => !agree(target, index(deck), l));
    const message = `The edits cannot be combined: ${describe(target, b)}`;
    return { ok: false, conflicts: [conflict(target, at < 0 ? proposal.length - 1 : at, message)], errors: [] };
  }
  // The merged document must be valid. Two edits can put the same element in two places, or together leave a group
  // empty.
  const duplicate = m.duplicates[0];
  if (duplicate !== undefined) {
    const target = m.holders.has(`element:${duplicate}`) ? `element:${duplicate}` : `slide:${duplicate}`;
    return {
      ok: false,
      conflicts: [conflict(target, changedBy(target), `The edits would put ${describe(target, b)} in two places.`)],
      errors: [],
    };
  }
  for (const [target, members] of m.orders) {
    const group = `element:${target.slice("order:".length)}`;
    if (members.length || !m.holders.has(group) || !l.orders.get(target)?.length || !p.orders.get(target)?.length) continue;
    return {
      ok: false,
      conflicts: [conflict(target, changedBy(target), `The edits would leave ${describe(group, b)} empty.`)],
      errors: [],
    };
  }
  return { ok: true, operations };
}
