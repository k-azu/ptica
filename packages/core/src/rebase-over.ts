// Puts an edit that must win on a document that changed since it was written: what a person typed while an agent's
// change committed, or the operations that take an earlier change back. rebaseFrom refuses such an edit when both sides
// changed the same target. Here the edit applies wherever its target still exists, and the rest of the document keeps
// what the other side made of it.

import { applyOperation, type Changes, emptyChanges, getTextBody, locateElement, mergeChanges, OperationError } from "./apply.ts";
import { selectOperations } from "./change-units.ts";
import { coreValidation } from "./check-schemas.ts";
import type { Operation, OperationOf } from "./drawing-operations.ts";
import type { Deck, Section, Slide, SlideElement, TextBody } from "./drawing-view.ts";
import { RULES } from "./edit-rules.ts";
import { mapElementReferences, mapElements, referenceResolves, walkElements } from "./element-traits.ts";
import { mergeById } from "./rebase/merge-by-id.ts";
import { rebaseFrom } from "./rebase.ts";
import { mergeSections } from "./sections.ts";
import { semanticChecks } from "./semantics.ts";
import { sameJson } from "./snapshot.ts";
import { replaceParagraphs } from "./text-format.ts";

interface RebasedOver {
  /** The operations for the current document, with those that the rules of the editor derive from them, except page numbers. */
  operations: Operation[];
  /** The current document after them. */
  deck: Deck;
  /** The indexes of the operations that were left out: their target is gone, or the document would not allow them. */
  dropped: number[];
  /** Whether both sides changed the same content, so that something of the other side gave way. */
  conflict: boolean;
}

/**
 * Rebases operations written for `start` onto `current` as {@link rebaseFrom} does, and where it conflicts, lets the
 * operations win. An operation writes only what it names: text typed into a shape that moved meanwhile keeps the move.
 * Text that both sides changed becomes the text of the operations, since positions in one text mean nothing in the
 * other. An operation whose target is gone is dropped, and so is one that an editor would refuse on this document, such
 * as deleting an image that other content uses by now. What already has the wanted state is left as it is, so that
 * putting the same edit over its own result changes nothing.
 *
 * `picked` selects some of the operations by index. They keep the places among siblings that all of them together give.
 * `unplaced` names slides and elements whose place another edit settles: this one neither moves them nor places others
 * by them.
 *
 * Throws an OperationError when the operations do not apply to `start`.
 */
export function rebaseOver(
  start: Deck,
  operations: readonly Operation[],
  current: Deck,
  picked: (index: number) => boolean = () => true,
  unplaced: ReadonlySet<string> = new Set(),
): RebasedOver {
  const all = operations.every((_, i) => picked(i));
  if (all && start === current) {
    const deck = operations.reduce((next, op) => applyOperation(next, op).deck, current);
    return { operations: [...operations], deck, dropped: [], conflict: false };
  }
  const selected = all ? { ok: true as const, operations } : selectOperations(start, operations, picked);
  if (selected.ok) {
    const rebased = rebaseFrom(start, selected.operations, current);
    const taken = rebased.ok && complete(current, rebased.operations);
    if (taken) return { ...taken, dropped: [], conflict: false };
  }
  const placed: Step[] = [];
  const dropped: number[] = [];
  let intended = start;
  let latest = current;
  for (const [index, op] of operations.entries()) {
    const next = applyOperation(intended, op).deck;
    // A redundant operation must not write over what the other side made of its target.
    if (picked(index) && !sameJson(intended, next))
      try {
        const adapted = adapt(op, intended, next, latest, unplaced);
        const result = adapted.reduce((deck, each) => applyOperation(deck, each).deck, latest);
        // What already has the wanted state takes no operation, which the rules of the editor would follow.
        if (sameJson(result, latest)) placed.push({ index, operations: [] });
        else {
          placed.push({ index, operations: adapted });
          latest = result;
        }
      } catch (error) {
        if (!(error instanceof OperationError)) throw error;
        dropped.push(index);
      }
    intended = next;
  }
  const sections = operations.some((op, i) => picked(i) && op.type === "setDeckProps" && "sections" in op.props);
  const kept = allowed(current, placed, (deck) =>
    sections ? mergeSections([{ before: start, after: intended }], current, deck) : undefined,
  );
  for (const { index } of placed) if (!kept.steps.some((step) => step.index === index)) dropped.push(index);
  // The picked operations can fail to stand apart from the others on a document that nobody else changed.
  const conflict = selected.ok || !rebaseFrom(start, operations, current).ok;
  return { ...kept.taken, dropped: dropped.sort((a, b) => a - b), conflict };
}

type Step = { index: number; operations: Operation[] };
/** The sections that the edit gives a document, or undefined when it does not set them. */
type SectionsOf = (deck: Deck) => Section[] | null | undefined;
type Taken = { operations: Operation[]; deck: Deck };

/** The steps that the editor takes on the document, with the operations that settle what they leave behind. */
function allowed(current: Deck, steps: readonly Step[], sections: SectionsOf): { steps: readonly Step[]; taken: Taken } {
  const attempt = (candidate: readonly Step[]) => {
    try {
      const taken = complete(
        current,
        settled(
          current,
          candidate.flatMap((step) => step.operations),
          sections,
        ),
      );
      return taken && { steps: candidate, taken };
    } catch (error) {
      // A step can need an earlier one that was left out.
      if (error instanceof OperationError) return undefined;
      throw error;
    }
  };
  const whole = attempt(steps);
  if (whole) return whole;
  // Build up from nothing, and keep each step that the document takes.
  let best: { steps: readonly Step[]; taken: Taken } = { steps: [], taken: { operations: [], deck: current } };
  for (const step of steps) best = attempt([...best.steps, step]) ?? best;
  return best;
}

/**
 * The operations with those of the editor's rules, or undefined when the editor would refuse them. The page numbers and
 * the other slots that a rule hides from the hooks are left to the editor, which writes them again in any case.
 */
function complete(current: Deck, operations: readonly Operation[]): Taken | undefined {
  const result: Operation[] = [];
  let deck = current;
  let changes: Changes = emptyChanges();
  const apply = (op: Operation) => {
    const applied = applyOperation(deck, op);
    deck = applied.deck;
    changes = mergeChanges(changes, applied.changes);
    result.push(op);
  };
  try {
    for (const op of operations) apply(op);
    if (sameJson(deck, current)) return { operations: [], deck: current };
    for (const rule of RULES) if (!rule.hiddenFromHooks) for (const op of rule.derive(current, deck, { operations, changes })) apply(op);
  } catch (error) {
    if (error instanceof OperationError) return undefined;
    throw error;
  }
  const invalid = sameJson(deck, current) ? 0 : errors(deck);
  return invalid && invalid > errors(current) ? undefined : { operations: result, deck };
}

/** The editor checks what only some models allow, such as that of Office. */
const ANY_MODEL = { ...coreValidation, acceptsFocusArea: true };

function errors(deck: Deck): number {
  let count = 0;
  for (const diagnostics of semanticChecks(deck, undefined, ANY_MODEL)) count += diagnostics.filter((d) => d.severity === "error").length;
  return count;
}

/** The operation as the latest document takes it: none when there is nothing left to do, and an error when it cannot. */
function adapt(op: Operation, intended: Deck, next: Deck, latest: Deck, unplaced: ReadonlySet<string>): Operation[] {
  switch (op.type) {
    case "insertSlide":
      if (latest.slides.some((slide) => slide.id === op.slide.id)) return [];
      return placeNear(op, next, latest, unplaced);
    case "insertElement":
      return locateElement(latest, op.element.id) ? [] : placeNear(op, next, latest, unplaced);
    case "moveSlide":
      return unplaced.has(op.slideId) ? [] : placeNear(op, next, latest, unplaced);
    case "moveElement":
      return unplaced.has(op.elementId) ? [] : placeNear(op, next, latest, unplaced);
    case "insertAsset":
      return latest.assets.some((asset) => asset.id === op.asset.id) ? [] : [op];
    case "deleteSlide":
      return latest.slides.some((slide) => slide.id === op.slideId) ? [op] : [];
    case "deleteElement":
      return locateElement(latest, op.elementId) ? [op] : [];
    case "deleteAsset":
      return latest.assets.some((asset) => asset.id === op.assetId) ? [op] : [];
    case "replaceText":
    case "formatText":
    case "setParagraphProps":
      return adaptText(op, intended, next, latest);
    case "insertTableAxis":
      return [withCellIds(op, latest)];
    case "setDeckProps":
      return adaptSettings(op, intended, next, latest);
    default:
      return [op];
  }
}

/** The settings that the edit writes, with only those of the masters and layouts that it changes, although a setting holds all. */
function adaptSettings(op: OperationOf<"setDeckProps">, intended: Deck, next: Deck, latest: Deck): Operation[] {
  // The sections hold the slides of the whole edit, so settled sets them at the end.
  const { sections: _, ...settings } = op.props;
  const merged = <T extends { id: string }>(before: T[] = [], after: T[] = [], now: T[] = []): T[] | null => {
    const list = mergeById(before, after, now);
    return list.length ? list : null;
  };
  if (settings.masters !== undefined) settings.masters = merged(intended.masters, next.masters, latest.masters);
  if (settings.masterLayouts !== undefined)
    settings.masterLayouts = merged(intended.masterLayouts, next.masterLayouts, latest.masterLayouts);
  return Object.keys(settings).length ? [{ ...op, props: settings }] : [];
}

/** Text positions hold only in the text they were made for. In another text, the paragraphs that the operation gave go in. */
function adaptText(
  op: OperationOf<"replaceText" | "formatText" | "setParagraphProps">,
  intended: Deck,
  next: Deck,
  latest: Deck,
): Operation[] {
  const body = (deck: Deck): TextBody => getTextBody(deck, op.elementId, op.cellId, op.textSlot);
  const now = body(latest);
  if (sameJson(body(intended).paragraphs, now.paragraphs)) return [op];
  const { paragraphs } = body(next);
  if (sameJson(paragraphs, now.paragraphs)) return [];
  if (locateElement(latest, op.elementId)!.element.type === "shape")
    return [{ type: "setElementProps", elementId: op.elementId, props: { text: { ...now, paragraphs } } }];
  return replaceParagraphs(op, now, paragraphs);
}

/**
 * Keeps the place among the siblings that both documents have, as late as they allow, so that what the other side put in
 * the same gap comes first. What is already between them stays where it is.
 */
function placeNear(
  op: OperationOf<"insertSlide" | "moveSlide" | "insertElement" | "moveElement">,
  next: Deck,
  latest: Deck,
  unplaced: ReadonlySet<string>,
): Operation[] {
  const siblings = (deck: Deck): string[] => {
    if (op.type === "insertSlide" || op.type === "moveSlide") return deck.slides.map((slide) => slide.id);
    if (op.parentId !== null) {
      const parent = locateElement(deck, op.parentId)?.element;
      return parent?.type === "group" ? parent.children.map((element) => element.id) : [];
    }
    return deck.slides.find((slide) => slide.id === op.slideId)?.elements.map((element) => element.id) ?? [];
  };
  const id =
    op.type === "insertSlide"
      ? op.slide.id
      : op.type === "moveSlide"
        ? op.slideId
        : op.type === "insertElement"
          ? op.element.id
          : op.elementId;
  const now = siblings(latest);
  const at = now.indexOf(id);
  const others = now.filter((sibling) => sibling !== id);
  const wanted = siblings(next).filter((sibling) => sibling === id || (!unplaced.has(sibling) && others.includes(sibling)));
  const place = wanted.indexOf(id);
  const [before, after] = [wanted.slice(0, place), wanted.slice(place + 1)].map((list) => list.map((sibling) => others.indexOf(sibling)));
  const first = Math.max(-1, ...before!) + 1;
  const last = Math.min(others.length, ...after!);
  // Where the orders cross, the nearest sibling before it decides.
  if (first > last) return [{ ...op, index: before!.at(-1)! + 1 }];
  return at >= first && at <= last ? [] : [{ ...op, index: last }];
}

/** A row or column takes one ID for each cell it adds, whose number changes with the other axis. */
function withCellIds(op: OperationOf<"insertTableAxis">, deck: Deck): Operation {
  const table = locateElement(deck, op.elementId)?.element;
  if (table?.type !== "table") return op;
  const most = Math.max(table.columns.length, table.rows.length);
  const ids = [...op.cellIds, ...Array.from({ length: most }, (_, i) => `${op.axisId}.${i + 1}`)];
  // Merged cells span the new row or column, so only trying tells how many cells it adds.
  for (let count = 0; count <= most; count++) {
    const candidate = { ...op, cellIds: ids.slice(0, count) };
    try {
      applyOperation(deck, candidate);
      return candidate;
    } catch (error) {
      if (!(error instanceof OperationError) || error.code !== "invalid-cell-ids") throw error;
    }
  }
  return op;
}

/**
 * The operations with what the two sides together make necessary: an emptied group goes, a line or a shape lets go of an
 * element that is not beside it, and the sections hold the slides that there are.
 */
function settled(current: Deck, operations: readonly Operation[], sections: SectionsOf): Operation[] {
  const result = [...operations];
  let deck = current;
  for (const op of result) deck = applyOperation(deck, op).deck;
  const add = (op: Operation) => {
    result.push(op);
    deck = applyOperation(deck, op).deck;
  };
  for (let empty = emptyGroup(deck, current); empty !== undefined; empty = emptyGroup(deck, current))
    add({ type: "deleteElement", elementId: empty });
  for (const op of detached(deck, current)) add(op);
  const wanted = sections(deck);
  if (wanted !== undefined && !sameJson(wanted ?? undefined, deck.sections)) add({ type: "setDeckProps", props: { sections: wanted } });
  return result;
}

const changedSlides = (deck: Deck, before: Deck): Slide[] => {
  const known = new Set(before.slides);
  return deck.slides.filter((slide) => !known.has(slide));
};

function emptyGroup(deck: Deck, before: Deck): string | undefined {
  let found: string | undefined;
  for (const slide of changedSlides(deck, before))
    walkElements(slide.elements, (element) => {
      if (element.type === "group" && !element.children.length) found ??= element.id;
    });
  return found;
}

/** The operations that let the shapes on the changed slides go of the elements that are not where a reference needs them. */
function detached(deck: Deck, before: Deck): Operation[] {
  const operations: Operation[] = [];
  for (const slide of changedSlides(deck, before))
    mapElements(slide.elements, (element: SlideElement, siblings) => {
      if (element.type !== "shape") return element;
      const next = mapElementReferences(element, (reference) =>
        referenceResolves(reference, element, siblings, () => new Set()) ? reference.id : undefined,
      );
      if (next !== element && next.type === "shape")
        operations.push({
          type: "setElementProps",
          elementId: element.id,
          props: { connections: next.connections ?? null, attachedTo: next.attachedTo ?? null },
        });
      return element;
    });
  return operations;
}
