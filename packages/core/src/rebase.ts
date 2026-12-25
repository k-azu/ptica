// Rebases a proposal, a list of operations written for an earlier version, onto the latest version.
// proposal-contract.integration.test.ts states what rebasing promises.
//
// Changing the same target concurrently is a conflict even when both edits set the same value. A merge must
// preserve both sides' changes, including the placement of new siblings. rebase/targets.ts lists the targets:
// elements, slides, settings of the deck, assets, sections and the order of each list of siblings.
// Moving an element or a slide among its siblings changes it. Only values decide. The
// concurrent operations are undone to recover the proposal's version and are not read otherwise, so two histories that
// end in the same document rebase a proposal alike.
//
// A conflict is not resolved. The proposal is not accepted, and its author makes a new one from the latest version.

import { applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck } from "./drawing-view.ts";
import { elementIds } from "./element-traits.ts";
import { place } from "./rebase/place.ts";
import { changed, dependencies, describe, differs, type Index, index, named, same, type Target } from "./rebase/targets.ts";
import { sameJson } from "./snapshot.ts";
import { findSurface } from "./surface.ts";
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
  /** The target blocking the edit, such as element:title, slide:s1, deck:theme or order:s1. Null if unknown. */
  target: string | null;
  message: string;
}

/** errors reports an operation that cannot be applied even at the proposal's version, which no rebasing can fix. */
export type RebaseResult = { ok: true; operations: Operation[] } | { ok: false; conflicts: Conflict[]; errors: Diagnostic[] };

function rewind(current: Deck, history: readonly CommittedOperation[]): Deck {
  let deck = current;
  for (let i = history.length - 1; i >= 0; i--) for (const op of history[i]!.inverse) deck = applyOperation(deck, op).deck;
  return deck;
}

/** Identify the failed operation's target even if a later step cancels its effect. */
function blockedTarget(op: Operation, deck: Deck): Target | null {
  if (op.type === "insertElement" || op.type === "moveElement") {
    if (op.type === "moveElement" && !locateElement(deck, op.elementId)) return `element:${op.elementId}`;
    if (op.type === "insertElement") {
      const duplicate = elementIds(op.element).find((id) => locateElement(deck, id));
      if (duplicate !== undefined) return `element:${duplicate}`;
    }
    if (op.parentId !== null && findSurface(deck, op.slideId)) return `element:${op.parentId}`;
    return `slide:${op.slideId}`;
  }
  if (op.type === "insertSlide") return `slide:${op.slide.id}`;
  if (op.type === "insertAsset") return `asset:${op.asset.id}`;
  if (op.type === "deleteAsset") return `asset:${op.assetId}`;
  const target = op.type === "setMetadata" ? op.target : op;
  if ("elementId" in target) return `element:${target.elementId}`;
  if ("slideId" in target) return `slide:${target.slideId}`;
  if ("sectionId" in target) return `section:${target.sectionId}`;
  return null;
}

/** The document after each operation, and which operation changed a target last. */
function trace(steps: readonly Deck[]) {
  // Only locating a conflict needs the intermediate indexes. Share them across conflict reports.
  const indexes: Index[] = [];
  const at = (i: number) => {
    indexes[i] ??= index(steps[i]!);
    return indexes[i];
  };
  const changedBy = (target: Target) => {
    for (let i = steps.length - 1; i > 0; i--) if (differs(target, at(i - 1), at(i))) return i - 1;
    return steps.length - 2;
  };
  return { at, changedBy };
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
    throw new OperationError("invalid-history", `The concurrent operations cannot be undone on the current document: ${error.message}`, {
      cause: error,
    });
  }
  return rebaseFrom(start, proposal, current);
}

/** The targets that an edit of `after` could write over: those that differ from `before`, without the deleted ones. */
export function changedTargets(before: Deck, after: Deck): string[] {
  if (before === after) return [];
  const [from, to] = [index(before), index(after)];
  return [...changed(from, to)].filter((target) => target.startsWith("deck:") || to.holders.has(target) || to.orders.has(target));
}

/**
 * The conflicts of operations with changes that `deck` holds already, but that the author of the operations does not know
 * of. `unknown` tells whether a target, as {@link changedTargets} names it, has such a change.
 */
export function unknownConflicts(deck: Deck, operations: readonly Operation[], unknown: (target: string) => boolean): Conflict[] {
  const steps = [deck];
  for (const op of operations) steps.push(applyOperation(steps.at(-1)!, op).deck);
  const { at, changedBy } = trace(steps);
  return [...changed(at(0), at(operations.length))]
    .filter(unknown)
    .map((target) => ({
      index: changedBy(target),
      code: "concurrent-edit" as const,
      target,
      message: `${sentence(describe(target, at(0)))} was changed concurrently.`,
    }))
    .sort((x, y) => x.index - y.index);
}

/**
 * Rebases operations written for `start` onto `current`, whatever made the difference between them. Only the two
 * documents count, as in rebase. `start` can be a document that no version had, such as that of a view with edits of
 * its own.
 */
export function rebaseFrom(start: Deck, proposal: readonly Operation[], current: Deck): RebaseResult {
  if (!proposal.length || sameJson(start, current)) return { ok: true, operations: [...proposal] };
  // The proposal is wrong by itself, whatever changed since, so this comes before any conflict.
  const steps: Deck[] = [start];
  for (const [i, op] of proposal.entries()) {
    try {
      steps.push(applyOperation(steps[i]!, op).deck);
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return {
        ok: false,
        conflicts: [],
        errors: [{ severity: "error", code: error.code, message: error.message, path: ["operations", i] }],
      };
    }
  }
  const { at: proposed, changedBy } = trace(steps);
  const [b, l, p] = [proposed(0), index(current), proposed(proposal.length)];
  const human = changed(b, l);
  const own = changed(b, p);
  const deleted = (target: Target) => b.holders.has(target) && !l.holders.has(target);
  const conflict = (target: Target, at: number, message: string): Conflict => ({
    index: at,
    code: deleted(target) ? "target-deleted" : "concurrent-edit",
    target: named(target),
    message,
  });
  const fail = (conflict: Conflict): RebaseResult => ({ ok: false, conflicts: [conflict], errors: [] });
  const both = [...own].filter((target) => human.has(target));
  if (both.length) {
    const conflicts = both.map((target) =>
      conflict(target, changedBy(target), `${sentence(describe(target, b))} was ${deleted(target) ? "deleted" : "changed"} concurrently.`),
    );
    return { ok: false, conflicts: conflicts.sort((x, y) => x.index - y.index), errors: [] };
  }
  // Check dependencies in both directions: what the proposal changed may need a target that a person deleted
  // concurrently, and what a person changed may need a target that the stale proposal deletes.
  for (const [targets, at, without] of [
    [own, p, l],
    [human, l, p],
  ] as const)
    for (const target of targets) {
      const needed = dependencies(target, at).find((dependency) => b.holders.has(dependency) && !without.holders.has(dependency));
      if (!needed) continue;
      return fail(
        targets === own
          ? conflict(needed, changedBy(target), `${sentence(describe(needed, b))} was deleted concurrently.`)
          : conflict(needed, changedBy(named(needed)), `${sentence(describe(target, l))} now depends on ${describe(needed, b)}.`),
      );
    }
  // Apply the operations to the latest version. Only the place of an insertion or a move among siblings changes.
  const operations: Operation[] = [];
  const merged: Deck[] = [];
  let latest = current;
  for (const [i, op] of proposal.entries()) {
    // A redundant move must not move an existing sibling past a concurrent insertion.
    if ((op.type === "moveElement" || op.type === "moveSlide") && sameJson(steps[i], steps[i + 1])) {
      merged.push(latest);
      continue;
    }
    const mapped = place(op, steps[i + 1]!, latest);
    if ("conflict" in mapped)
      return fail(conflict(mapped.conflict, i, `The edit cannot preserve ${describe(mapped.conflict, b)} after a concurrent reorder.`));
    try {
      latest = applyOperation(latest, mapped).deck;
      operations.push(mapped);
    } catch (error) {
      if (!(error instanceof OperationError)) throw error;
      return fail({
        index: i,
        code: error.code === "not-found" ? "target-deleted" : "concurrent-edit",
        target: blockedTarget(op, latest),
        message: `The concurrent changes prevent this edit: ${error.message}`,
      });
    }
    merged.push(latest);
  }
  // The merged document must have each side's changes: an operation can also change targets it does not name, such as
  // the flow layout of a slide.
  const m = index(latest);
  for (const target of new Set([...human, ...own])) {
    if (same(target, m, own.has(target) ? p : l)) continue;
    const at = own.has(target) ? changedBy(target) : merged.findIndex((deck) => !same(target, index(deck), l));
    return fail(conflict(target, at < 0 ? proposal.length - 1 : at, `The edits cannot be combined: ${describe(target, b)}`));
  }
  // The merged document must be valid. Two edits can introduce a duplicate ID across any entity kinds, or together
  // leave a group empty.
  const duplicate = m.duplicates[0];
  if (duplicate !== undefined) {
    const target = own.has(duplicate.second) ? duplicate.second : own.has(duplicate.first) ? duplicate.first : duplicate.second;
    return fail(conflict(target, changedBy(target), `The edits would create a duplicate ID (${duplicate.id}).`));
  }
  for (const [target, members] of m.orders) {
    const group: Target = `element:${target.slice("order:".length)}`;
    if (members.length || !m.holders.has(group) || !l.orders.get(target)?.length || !p.orders.get(target)?.length) continue;
    return fail(conflict(target, changedBy(target), `The edits would leave ${describe(group, b)} empty.`));
  }
  return { ok: true, operations };
}
