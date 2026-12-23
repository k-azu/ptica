// Puts an edit that must win on a document that changed since it was written: what a person typed while an agent's
// change committed, or the operations that take an earlier change back. rebaseFrom refuses such an edit when both sides
// changed the same target. Here the edit applies wherever its target still exists, and the rest of the document keeps
// what the other side made of it.

import { applyOperation, type Changes, emptyChanges, getTextBody, locateElement, mergeChanges, OperationError } from "./apply.ts";
import { surfaceAssetIds } from "./asset-references.ts";
import { selectOperations } from "./change-units.ts";
import { coreValidation } from "./check-schemas.ts";
import type { Operation, OperationOf } from "./drawing-operations.ts";
import type { Deck, Section, Slide, SlideElement, TextBody } from "./drawing-view.ts";
import { RULES } from "./edit-rules.ts";
import { documentIds, elementIds, mapElementReferences, mapElements, referenceResolves, uniqueId, walkElements } from "./element-traits.ts";
import { followHeaderFooter } from "./header-footer.ts";
import { mergeById } from "./rebase/merge-by-id.ts";
import { rebaseFrom } from "./rebase.ts";
import { mergeSections } from "./sections.ts";
import { semanticChecks } from "./semantics.ts";
import { sameJson } from "./snapshot.ts";
import { replaceParagraphs } from "./text-format.ts";
import type { Diagnostic } from "./validate.ts";

/** An operation that was left out though its target is there, with the document that it was written for before and after it. */
export interface Refusal {
  before: Deck;
  after: Deck;
  errors: readonly Diagnostic[];
}

interface RebasedOver {
  /** The operations for the current document, with those that the rules of the editor derive from them, except page numbers. */
  operations: Operation[];
  /** The current document after them. */
  deck: Deck;
  /** The indexes of the operations that were left out: their target is gone, or the document would not allow them. */
  dropped: number[];
  /** The ones of them that the document would not allow. */
  refused: Refusal[];
  /** Whether both sides changed the same content, so that something of the other side gave way. */
  conflict: boolean;
}

/**
 * Rebases operations written for `start` onto `current` as {@link rebaseFrom} does, and where it conflicts, lets the
 * operations win. An operation writes only what it names: text typed into a shape that moved meanwhile keeps the move.
 * Text that both sides changed becomes the text of the operations, since positions in one text mean nothing in the
 * other. An operation whose target is gone is dropped, and so is one that an editor would refuse on this document, such
 * as deleting a layout that other slides use by now. An image that other content shows stays, and is not counted as
 * dropped. What already has the wanted state is left as it is, so that putting the same edit over its own result changes
 * nothing.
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
    return { operations: [...operations], deck, dropped: [], refused: [], conflict: false };
  }
  const selected = all ? { ok: true as const, operations } : selectOperations(start, operations, picked);
  if (selected.ok) {
    const rebased = rebaseFrom(start, selected.operations, current);
    if (rebased.ok) {
      const { operations: taken, deck, wrong } = check(start, current, () => rebased.operations);
      if (!wrong) return { operations: taken, deck, dropped: [], refused: [], conflict: false };
    }
  }
  const end = operations.reduce((deck, op) => applyOperation(deck, op).deck, start);
  const placed: Step[] = [];
  const dropped: number[] = [];
  const refused: Refusal[] = [];
  let intended = start;
  let latest = current;
  for (const [index, op] of operations.entries()) {
    const next = applyOperation(intended, op).deck;
    const step = { index, before: intended, after: next, sections: op.type === "setDeckProps" && "sections" in op.props };
    // A redundant operation must not write over what the other side made of its target.
    if (picked(index) && !sameJson(intended, next))
      try {
        const adapted = adapt(op, { intended, next, end, latest, unplaced });
        const result = adapted.reduce((deck, each) => applyOperation(deck, each).deck, latest);
        // What already has the wanted state takes no operation, which the rules of the editor would follow.
        if (sameJson(result, latest)) placed.push({ ...step, operations: [] });
        else {
          placed.push({ ...step, operations: adapted });
          latest = result;
        }
      } catch (error) {
        dropped.push(index);
        const diagnostic = diagnosticOf(error);
        if (!homeless(op, next, latest, diagnostic)) refused.push({ ...step, errors: [diagnostic] });
      }
    intended = next;
  }
  const kept = allowed(start, current, placed, (deck) => mergeSections([{ before: start, after: end }], current, deck));
  for (const step of placed)
    if (!kept.steps.includes(step)) {
      dropped.push(step.index);
      refused.push({ ...step, errors: kept.errors });
    }
  // The picked operations can fail to stand apart from the others on a document that nobody else changed.
  const conflict = selected.ok || !rebaseFrom(start, operations, current).ok;
  return {
    operations: kept.operations,
    deck: kept.deck,
    dropped: dropped.sort((a, b) => a - b),
    refused,
    conflict,
  };
}

/** An operation as the current document takes it, with its own document before and after it. */
interface Step {
  index: number;
  before: Deck;
  after: Deck;
  operations: Operation[];
  /** It also sets the sections, which hold the slides of the whole edit. So they are worked out at the end. */
  sections: boolean;
}
/** What the editor makes of operations, and the errors for which it would refuse them. */
interface Checked {
  operations: Operation[];
  deck: Deck;
  errors: Diagnostic[];
  /** The number of errors, infinite when an operation does not apply. */
  wrong: number;
}

/** The error of an operation that does not apply. Anything else is a fault. */
function diagnosticOf(error: unknown): Diagnostic {
  if (!(error instanceof OperationError)) throw error;
  return { severity: "error", code: error.code, message: error.message, path: [] };
}

/** Whether an element has nowhere to come back to: its slide is gone, or its group with everything else that was in it. */
function homeless(op: Operation, next: Deck, latest: Deck, error: Diagnostic): boolean {
  if (op.type !== "insertElement" || error.code !== "not-found") return false;
  if (op.parentId === null) return !latest.slides.some((slide) => slide.id === op.slideId);
  if (locateElement(latest, op.parentId)) return false;
  return !childrenOf(next, op).some((sibling) => sibling !== op.element.id && locateElement(latest, sibling));
}

/**
 * The steps that the editor takes on the document, with the operations that settle what they leave behind, and the errors
 * of all the steps together, for which it would refuse the others.
 */
function allowed(
  start: Deck,
  current: Deck,
  steps: readonly Step[],
  sections: (deck: Deck) => Section[] | null,
): Checked & { steps: readonly Step[] } {
  type Attempt = Checked & { steps: readonly Step[] };
  const attempt = (candidate: readonly Step[]): Attempt => {
    const operations = candidate.flatMap((step) => step.operations);
    const wanted = candidate.some((step) => step.sections) ? sections : undefined;
    return { ...check(start, current, () => settled(current, operations, wanted)), steps: candidate };
  };
  const whole = attempt(steps);
  let best = whole;
  // Leave out the step without which the fewest errors stay, so that steps that only work together stay together. The
  // later steps come first: an edit usually makes a layout before the slides that use it, and undoes that in reverse.
  while (best.wrong && best.steps.length) {
    let fewest: Attempt | undefined;
    for (const step of best.steps.toReversed()) {
      const without = attempt(best.steps.filter((other) => other !== step));
      if (!fewest || without.wrong < fewest.wrong) fewest = without;
      if (!fewest.wrong) break;
    }
    best = fewest!;
  }
  // A step left out on the way can work beside those that stay.
  if (whole.steps.length - best.steps.length > 1)
    for (const step of steps) {
      if (best.steps.includes(step)) continue;
      const more = attempt(steps.filter((other) => other === step || best.steps.includes(other)));
      if (!more.wrong) best = more;
    }
  return { ...best, errors: whole.errors };
}

/** The editor checks what only some models allow, such as that of Office. */
const ANY_MODEL = { ...coreValidation, acceptsFocusArea: true };

/** What the editor would make of the operations. Without an earlier operation that was left out, one can fail to apply. */
function check(start: Deck, current: Deck, operations: () => readonly Operation[]): Checked {
  try {
    const completed = complete(start, current, operations());
    const errors = [...semanticChecks(completed.deck, undefined, ANY_MODEL)].flat().filter(({ severity }) => severity === "error");
    return { ...completed, errors, wrong: errors.length };
  } catch (error) {
    return { operations: [], deck: current, errors: [diagnosticOf(error)], wrong: Number.POSITIVE_INFINITY };
  }
}

/**
 * The operations with those that the footers of newer slides and the rules of the editor add. The page numbers and the
 * other slots that a rule hides from the hooks are left to the editor, which writes them again in any case. Throws an
 * OperationError when an operation does not apply.
 */
function complete(start: Deck, current: Deck, operations: readonly Operation[]): Pick<Checked, "operations" | "deck"> {
  const result: Operation[] = [];
  let deck = current;
  let changes: Changes = emptyChanges();
  const apply = (op: Operation) => {
    const applied = applyOperation(deck, op);
    deck = applied.deck;
    changes = mergeChanges(changes, applied.changes);
    result.push(op);
  };
  for (const op of operations) apply(op);
  if (!sameJson(deck.headerFooter, current.headerFooter)) for (const op of followHeaderFooter(start, current, deck)) apply(op);
  if (sameJson(deck, current)) return { operations: [], deck: current };
  for (const rule of RULES) if (!rule.hiddenFromHooks) for (const op of rule.derive(current, deck, { operations, changes })) apply(op);
  return { operations: result, deck };
}

/** The documents that an operation goes between. */
interface Documents {
  /** The document that the edit was written for, before and after this operation, and after the whole edit. */
  intended: Deck;
  next: Deck;
  end: Deck;
  /** The current document with the operations before this one. */
  latest: Deck;
  unplaced: ReadonlySet<string>;
}

/** The operation as the latest document takes it: none when there is nothing left to do, and an error when it cannot. */
function adapt(op: Operation, at: Documents): Operation[] {
  const { intended, next, latest, unplaced } = at;
  switch (op.type) {
    case "insertSlide":
      return latest.slides.some((slide) => slide.id === op.slide.id) ? [] : placeNear(op, at);
    case "insertElement":
      return locateElement(latest, op.element.id) ? [] : placeNear(op, at);
    case "moveSlide":
      return unplaced.has(op.slideId) ? [] : placeNear(op, at);
    case "moveElement":
      return unplaced.has(op.elementId) ? [] : placeNear(op, at);
    case "insertAsset":
      return latest.assets.some((asset) => asset.id === op.asset.id) ? [] : [op];
    case "deleteSlide": {
      const { elements } = intended.slides.find((slide) => slide.id === op.slideId)!;
      return deleteWith(
        op,
        elements,
        latest.slides.some((slide) => slide.id === op.slideId),
        at,
      );
    }
    case "deleteElement": {
      const { element } = locateElement(intended, op.elementId)!;
      return deleteWith(op, [element], locateElement(latest, op.elementId) !== undefined, at);
    }
    case "deleteAsset":
      return latest.assets.some((asset) => asset.id === op.assetId) ? [op] : [];
    case "replaceText":
    case "formatText":
    case "setParagraphProps":
      return adaptText(op, intended, next, latest);
    case "insertTableAxis":
      return [withCellIds(op, latest)];
    case "setDeckProps":
      return adaptSettings(op, at);
    default:
      return [op];
  }
}

/**
 * Deletes a slide or an element, when it is still there, and what the other side took out of it. An element that the edit
 * itself puts elsewhere, such as out of a group, stays.
 */
function deleteWith(
  op: OperationOf<"deleteSlide" | "deleteElement">,
  held: readonly SlideElement[],
  present: boolean,
  { latest, end }: Documents,
): Operation[] {
  const result: Operation[] = present ? [op] : [];
  let deck = present ? applyOperation(latest, op).deck : latest;
  for (const elementId of held.flatMap(elementIds)) {
    if (!locateElement(deck, elementId) || locateElement(end, elementId)) continue;
    const taken: Operation = { type: "deleteElement", elementId };
    result.push(taken);
    deck = applyOperation(deck, taken).deck;
  }
  return result;
}

/** The settings that the edit writes, with only those of the masters and layouts that it changes, although a setting holds all. */
function adaptSettings(op: OperationOf<"setDeckProps">, { intended, next, latest }: Documents): Operation[] {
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
  { next, latest, unplaced }: Documents,
): Operation[] {
  let placed = op;
  if ("parentId" in op && op.parentId !== null) {
    const parent = locateElement(latest, op.parentId);
    if (parent) {
      const slideId = latest.slides[parent.slideIndex]!.id;
      if (slideId !== op.slideId) placed = { ...op, slideId };
    }
  }
  const id =
    placed.type === "insertSlide"
      ? placed.slide.id
      : placed.type === "moveSlide"
        ? placed.slideId
        : placed.type === "insertElement"
          ? placed.element.id
          : placed.elementId;
  const siblings = (deck: Deck) => ("parentId" in placed ? childrenOf(deck, placed) : deck.slides.map((slide) => slide.id));
  const [beside, now] = [siblings(next), siblings(latest)];
  const at = now.indexOf(id);
  const others = now.filter((sibling) => sibling !== id);
  const wanted = beside.filter((sibling) => sibling === id || (!unplaced.has(sibling) && others.includes(sibling)));
  const place = wanted.indexOf(id);
  const [before, after] = [wanted.slice(0, place), wanted.slice(place + 1)].map((list) => list.map((sibling) => others.indexOf(sibling)));
  const first = Math.max(-1, ...before!) + 1;
  const last = Math.min(others.length, ...after!);
  // Where the orders cross, the nearest sibling before it decides.
  if (first > last) return [{ ...placed, index: before!.at(-1)! + 1 }];
  return at >= first && at <= last ? [] : [{ ...placed, index: last }];
}

/** The elements directly on the slide, or in the group on it. */
function childrenOf(deck: Deck, { slideId, parentId }: Pick<OperationOf<"insertElement">, "slideId" | "parentId">): string[] {
  const parent = parentId === null ? undefined : locateElement(deck, parentId)?.element;
  const elements =
    parentId === null ? deck.slides.find((slide) => slide.id === slideId)?.elements : parent?.type === "group" && parent.children;
  return (elements || []).map((element) => element.id);
}

/** A row or column takes one ID for each cell it adds, whose number changes with the other axis. */
function withCellIds(op: OperationOf<"insertTableAxis">, deck: Deck): Operation {
  const table = locateElement(deck, op.elementId)?.element;
  if (table?.type !== "table") return op;
  const most = Math.max(table.columns.length, table.rows.length);
  const used = documentIds(deck);
  for (const id of op.cellIds) used.add(id);
  const prefix = op.axisId.slice(0, 100);
  const extra = Array.from({ length: Math.max(0, most - op.cellIds.length) }, () => uniqueId(used, (n) => `${prefix}.${n + 1}`));
  const ids = [...op.cellIds, ...extra];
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
 * The operations with what the two sides together make necessary: an image that the document shows stays, an emptied
 * group goes, a line or a shape lets go of an element that is not beside it, and the sections hold the slides that there
 * are.
 */
function settled(current: Deck, operations: readonly Operation[], sections?: (deck: Deck) => Section[] | null): Operation[] {
  const result: Operation[] = [];
  let deck = current;
  const add = (op: Operation) => {
    result.push(op);
    deck = applyOperation(deck, op).deck;
  };
  for (const op of operations) if (op.type !== "deleteAsset") add(op);
  if (result.length < operations.length) {
    const shown = new Set([...deck.slides, ...(deck.masters ?? []), ...(deck.masterLayouts ?? [])].flatMap(surfaceAssetIds));
    for (const op of operations) if (op.type === "deleteAsset" && !shown.has(op.assetId)) add(op);
  }
  for (let empty = emptyGroup(deck, current); empty !== undefined; empty = emptyGroup(deck, current))
    add({ type: "deleteElement", elementId: empty });
  for (const op of detached(deck, current)) add(op);
  const wanted = sections?.(deck);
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
