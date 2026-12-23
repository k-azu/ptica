// What an agent changed for one request, and taking it back. A change goes into the document as ordinary edits, and
// taking it back is an ordinary edit too. The document tells what is left of a change, except where others changed the
// same content: there it does not tell a change that was edited from one that was taken back and edited then. So the
// caller keeps where each write stands (Standing): a write stands from its commit, until it is taken back or undone.

import { applyOperation, locateElement, OperationError } from "./apply.ts";
import { surfaceAssetIds } from "./asset-references.ts";
import { type ChangeUnit, changeUnits, joinUnits, type UnitMember } from "./change-units.ts";
import { coreValidation } from "./check-schemas.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, MasterLayout, Slide, SlideMaster } from "./drawing-view.ts";
import { elementIds, elementReferences, walkElements } from "./element-traits.ts";
import { withoutNumber } from "./page-numbering.ts";
import { keepsValue, overwrites } from "./rebase/three-way.ts";
import { type Refusal, rebaseOver } from "./rebase-over.ts";
import { mergeSections } from "./sections.ts";
import { semanticChecks } from "./semantics.ts";
import { memoizeOnSnapshot, sameJson } from "./snapshot.ts";
import type { Diagnostic } from "./validate.ts";

/** The editor checks what only some models allow, such as that of Office. */
const ANY_MODEL = { ...coreValidation, acceptsFocusArea: true };

/** One write of an agent. The operations are those that the editor committed, so they lead from `before` to `after`. */
export interface AiChangeStep {
  readonly before: Deck;
  readonly after: Deck;
  readonly operations: readonly Operation[];
}

/** What an agent changed for one request, in one or more writes. A step does not change once it is made. */
export interface AiChange {
  readonly id: string;
  readonly title: string;
  readonly request?: string;
  readonly summary?: string;
  readonly steps: readonly AiChangeStep[];
}

/** A part of a change that can be taken back on its own: a slide, the order of the slides or the deck, or some together. */
export interface ChangePart {
  /** The members joined with "+". It does not depend on the current document. */
  key: string;
  members: UnitMember[];
  /** The part is in the document: taking it back would change something. */
  applied: boolean;
  /** Content of the part was edited after the change, so taking it back may take that edit too. False unless applied. */
  editedSince: boolean;
}

/**
 * For each write of a change, the slides, the order and the deck where it stands: from its commit on, until it is taken
 * back or undone there. Taking a part back undoes only the writes that stand.
 */
export type Standing = readonly ReadonlySet<UnitMember>[];

/** What is left of a change in a document. */
export interface ChangeState {
  standing: Standing;
  /** In the order of the deck. */
  parts: ChangePart[];
}

/** The operations that undo a step, and the members of the units that each of them belongs to. */
interface Inverse {
  operations: Operation[];
  /** Undefined for the operation that keeps the sections in step with the slides, which goes with any slide it follows. */
  members: (readonly UnitMember[] | undefined)[];
  /** What else in the deck each of them needs, which a later edit can have removed because nothing used it any more. */
  needs: ReadonlySet<Need>[];
  /** The layouts and masters that each of them stops using, or removes. */
  frees: ReadonlySet<Need>[];
  /** The elements that each of them names, inserts, or deletes with what holds them. */
  elements: (readonly string[])[];
}

const inverses = new WeakMap<AiChangeStep, Inverse>();

function inverseOf(step: AiChangeStep): Inverse {
  const known = inverses.get(step);
  if (known) return known;
  const undone: { op: Operation; from: number }[] = [];
  let deck = step.before;
  for (const [from, operation] of step.operations.entries()) {
    const applied = applyOperation(deck, operation);
    // The editor numbers the pages again whenever slides come, go or move, so a new number is no change of the slide.
    if (!renumbers(operation, deck)) undone.unshift(...applied.inverse.map((op) => ({ op, from })));
    deck = applied.deck;
  }
  const operations = undone.map(({ op }) => op);
  // A part holds what its operations need in either direction: a new slide needs its new layout, and a deleted slide
  // that comes back needs the layout that was deleted with it.
  const membersOf = (units: readonly ChangeUnit[]) => {
    const members = new Map<number, UnitMember[]>();
    for (const unit of units) for (const i of unit.operations) members.set(i, unit.members);
    return (i: number) => members.get(i) ?? [];
  };
  const forward = membersOf(changeUnits(step.before, step.operations));
  const backward = membersOf(changeUnits(step.after, operations));
  const members = undone.map(({ op, from }, i) => {
    if (followsSlides(op, step)) return undefined;
    const both = [...forward(from), ...backward(i)];
    if (!both.length) return ["deck" as const];
    if (op.type !== "insertAsset" && op.type !== "deleteAsset") return both;
    // In the direction that removes an image, nothing uses it any more, which counts it to the deck. It belongs with
    // the slide that shows it in the other direction.
    const users = both.filter((member) => member !== "deck");
    return users.length ? users : both;
  });
  let latest = step.after;
  const needs: ReadonlySet<Need>[] = [];
  const frees: ReadonlySet<Need>[] = [];
  const elements: string[][] = [];
  for (const op of operations) {
    const before = latest;
    elements.push(elementsOf(op, before));
    latest = applyOperation(before, op).deck;
    // What the step itself removed, its own operations bring back.
    needs.push(new Set([...newNeeds(before, latest)].filter((need) => has(step.after, need))));
    const removed = mastersOf(before).filter((need) => !has(latest, need));
    frees.push(new Set([...newNeeds(latest, before), ...removed].filter((need) => !need.startsWith("asset:"))));
  }
  const inverse = { operations, members, needs, frees, elements };
  inverses.set(step, inverse);
  return inverse;
}

/** The elements of `deck` that the operation reaches, with those in what it inserts or deletes. */
function elementsOf(op: Operation, deck: Deck): string[] {
  if (op.type === "insertSlide") return op.slide.elements.flatMap(elementIds);
  if (op.type === "deleteSlide") return deck.slides.find((slide) => slide.id === op.slideId)!.elements.flatMap(elementIds);
  if (op.type === "insertElement") return elementIds(op.element);
  if (op.type === "deleteElement") return elementIds(locateElement(deck, op.elementId)!.element);
  const target = op.type === "setMetadata" ? op.target : op;
  return "elementId" in target ? [target.elementId] : [];
}

/** An image, a layout or a master that something in the document shows or uses. */
type Need = `${"asset" | "layout" | "master"}:${string}`;

const needsOf = memoizeOnSnapshot((surface: Slide | MasterLayout | SlideMaster): ReadonlySet<Need> => {
  const needs = new Set(surfaceAssetIds(surface).map((id): Need => `asset:${id}`));
  if ("masterLayoutId" in surface && surface.masterLayoutId) needs.add(`layout:${surface.masterLayoutId}`);
  if ("masterId" in surface) needs.add(`master:${surface.masterId}`);
  return needs;
});
const mastersOf = (deck: Deck): Need[] => [
  ...(deck.masters ?? []).map(({ id }): Need => `master:${id}`),
  ...(deck.masterLayouts ?? []).map(({ id }): Need => `layout:${id}`),
];
const surfaces = (deck: Deck) => [...deck.slides, ...(deck.masterLayouts ?? []), ...(deck.masters ?? [])];

/** What the slides, layouts, masters and settings that changed need and did not need before. */
function newNeeds(before: Deck, after: Deck): Set<Need> {
  const known = new Map(surfaces(before).map((surface) => [surface.id, surface]));
  const needs = new Set(before.defaultMasterLayoutId === after.defaultMasterLayoutId ? [] : defaultLayout(after));
  for (const surface of surfaces(after)) {
    const old = known.get(surface.id);
    if (old !== surface) for (const need of needsOf(surface)) if (!old || !needsOf(old).has(need)) needs.add(need);
  }
  return needs;
}

const defaultLayout = ({ defaultMasterLayoutId: id }: Deck): Need[] => (id ? [`layout:${id}`] : []);
const idOf = (need: Need) => need.slice(need.indexOf(":") + 1);
const listed = (deck: Deck, need: Need): readonly { id: string }[] =>
  (need.startsWith("asset:") ? deck.assets : need.startsWith("layout:") ? deck.masterLayouts : deck.masters) ?? [];
const has = (deck: Deck, need: Need) => listed(deck, need).some(({ id }) => id === idOf(need));

/** The operations that bring what is missing back from the document that had it, each to its place. */
function bringBack(missing: ReadonlySet<Need>, from: Deck, deck: Deck): Operation[] {
  const all = new Set(missing);
  // A layout needs its master, and both need the images that they show. A set also visits what is added on the way.
  for (const need of all) {
    const surface = need.startsWith("asset:") ? undefined : (listed(from, need).find(({ id }) => id === idOf(need)) as MasterLayout);
    if (surface) for (const other of needsOf(surface)) if (!has(deck, other)) all.add(other);
  }
  const merged = <T extends { id: string }>(kind: "asset" | "layout" | "master", source: readonly T[] = [], current: readonly T[] = []) => {
    const result = [...current];
    for (const [i, item] of source.entries()) {
      if (!all.has(`${kind}:${item.id}`)) continue;
      const previous = source.slice(0, i).findLast(({ id }) => result.some((other) => other.id === id));
      result.splice(result.findIndex(({ id }) => id === previous?.id) + 1, 0, item);
    }
    return result.length > current.length ? result : undefined;
  };
  const known = new Set(deck.assets.map(({ id }) => id));
  const assets = (merged("asset", from.assets, deck.assets) ?? []).flatMap((asset, index): Operation[] =>
    known.has(asset.id) ? [] : [{ type: "insertAsset", index, asset }],
  );
  const [masters, masterLayouts] = [merged("master", from.masters, deck.masters), merged("layout", from.masterLayouts, deck.masterLayouts)];
  if (!masters && !masterLayouts) return assets;
  return [...assets, { type: "setDeckProps", props: { ...(masters ? { masters } : {}), ...(masterLayouts ? { masterLayouts } : {}) } }];
}

/** Whether the operation gives a page number element another number and nothing else. */
function renumbers(op: Operation, deck: Deck): boolean {
  if (op.type !== "setElementProps" || !op.props.text || Object.keys(op.props).length !== 1) return false;
  const element = locateElement(deck, op.elementId)?.element;
  if (element?.type !== "shape" || !element.pageNumber || !element.text) return false;
  return sameJson(withoutNumber(element.text), withoutNumber(op.props.text));
}

const setsSections = (op: Operation) => op.type === "setDeckProps" && "sections" in op.props;
const movesSlides = (op: Operation) => op.type === "insertSlide" || op.type === "deleteSlide" || op.type === "moveSlide";

/** The editor writes the sections again when slides come, go or move. The sections themselves stay the same then. */
function followsSlides(op: Operation, { before, after, operations }: AiChangeStep): boolean {
  if (op.type !== "setDeckProps" || Object.keys(op.props).join() !== "sections" || !operations.some(movesSlides)) return false;
  const [from, to] = [before, after].map((deck) => new Map((deck.sections ?? []).map((section) => [section.id, section.name])));
  return from!.size === to!.size && [...from!].every(([id, name]) => to!.get(id) === name);
}

type Part = Pick<ChangeUnit, "key" | "members">;

const joined = new WeakMap<AiChange, Part[]>();

function partsOf(change: AiChange): Part[] {
  const known = joined.get(change) ?? joinParts(change);
  joined.set(change, known);
  return known;
}

function joinParts({ steps }: AiChange): Part[] {
  if (!steps.length) return [];
  const units = steps.flatMap((step) => inverseOf(step).members.map((members) => members ?? []));
  // An element that moved to another slide between two steps ties the slides together: its steps undo in their order. So
  // does a layout or a master that the change added: it can only go once nothing uses it.
  const ties = new Map<string, UnitMember[]>();
  for (const { members, elements, frees } of steps.map(inverseOf))
    for (const [i, own] of members.entries())
      for (const id of [...elements[i]!, ...[...frees[i]!].filter((need) => !has(steps[0]!.before, need))])
        ties.set(id, [...(ties.get(id) ?? []), ...(own ?? [])]);
  // A change of the sections themselves goes with the slides that the change put in them.
  const sections = steps.flatMap((step) => {
    const { operations, members } = inverseOf(step);
    const edited = operations.some((op, i) => members[i] && setsSections(op));
    return operations.flatMap((op, i) => ((setsSections(op) || movesSlides(op)) && members[i] ? [{ edited, members: members[i] }] : []));
  });
  const together = sections.some(({ edited }) => edited) ? [sections.flatMap(({ members }) => members)] : [];
  return joinUnits(steps[0]!.before, steps.at(-1)!.after, [...units, ...ties.values(), ...together]);
}

/** The operations that undo a step, and which of them to apply. */
interface Undoing {
  /** The document before the step with everything in it, also where `before` has only some slides. */
  source: Deck;
  needs: readonly ReadonlySet<Need>[];
  elements: readonly (readonly string[])[];
  before: Deck;
  after: Deck;
  operations: readonly Operation[];
  picked: (index: number) => boolean;
}
interface TakenBack {
  operations: Operation[];
  deck: Deck;
  /** The operations did not fit the document as they were. */
  conflict: boolean;
  /** Something that others changed goes too. */
  edited: boolean;
  /** Why something of the steps stays in the document. Empty when all of it goes. */
  refused: Diagnostic[];
}

/**
 * Takes the steps back from the document, the newest first. `part` picks the operations of the same steps that `edited`
 * speaks of, all of them unless given.
 */
function takeBack(steps: readonly Undoing[], deck: Deck, part: readonly Undoing[] = steps): TakenBack {
  const run = (unplaced?: ReadonlySet<string>[]): TakenBack => {
    const operations: Operation[] = [];
    let latest = deck;
    let conflict = false;
    let edited = false;
    const refused: Refusal[] = [];
    for (const [i, step] of [...steps.entries()].reverse()) {
      if (!step.operations.some((_, at) => step.picked(at))) continue;
      const on = latest;
      const missing = new Set(step.needs.flatMap((needs, at) => (step.picked(at) ? [...needs].filter((need) => !has(on, need)) : [])));
      const undo = (needed: ReadonlySet<Need>) => {
        const first = needed.size ? bringBack(needed, step.source, on) : [];
        const withFirst = (to: Deck) => first.reduce((next, op) => applyOperation(next, op).deck, to);
        // Where the step has only some slides, the rest of its document is that of the current one, without what is missing.
        const start = [...needed].every((need) => has(step.after, need)) ? step.after : withFirst(step.after);
        const base = withFirst(on);
        const result = rebaseOver(start, step.operations, base, step.picked, unplaced?.[i]);
        return { ...result, start, base, operations: [...first, ...result.operations] };
      };
      let currentMissing: ReadonlySet<Need> = missing;
      let result = undo(currentMissing);
      while (currentMissing.size) {
        // An operation whose own target is gone needs nothing any more; drop transitive dependencies until stable.
        const used = new Set([...surfaces(result.deck).flatMap((surface) => [...needsOf(surface)]), ...defaultLayout(result.deck)]);
        const needed = new Set([...currentMissing].filter((need) => used.has(need)));
        if (needed.size === currentMissing.size) break;
        currentMissing = needed;
        result = undo(currentMissing);
      }
      if (!edited) {
        const own = part === steps ? result : rebaseOver(result.start, step.operations, result.base, part[i]!.picked);
        edited = overwrites(result.start, result.base, own.deck);
      }
      refused.push(...result.refused);
      operations.push(...result.operations);
      latest = result.deck;
      conflict ||= result.conflict;
    }
    // An earlier step can remove what a later one had to leave.
    const left = refused.filter(({ before, after }) => keepsValue(before, after, latest));
    return { operations, deck: latest, conflict, edited, refused: [...new Set(left.flatMap(({ errors }) => errors))] };
  };
  const plain = run();
  if (!plain.conflict || steps.length < 2) return plain;
  // On a document that others changed, only the place before the first move counts: a place between two moves means
  // nothing there, and each step would leave its trace in the order.
  const moved = (step: Undoing) =>
    step.operations.flatMap((op, at) => {
      if (!step.picked(at)) return [];
      return op.type === "moveSlide" ? [op.slideId] : op.type === "moveElement" ? [op.elementId] : [];
    });
  const forced = { ...run(steps.map((_, i) => new Set(steps.slice(0, i).flatMap(moved)))), edited: plain.edited };
  // The sections of all the steps are merged at once too, with the slides where they are in the end.
  const sectioned = steps.filter((step) => step.operations.some((op, at) => step.picked(at) && setsSections(op)));
  if (sectioned.length < 2) return forced;
  const edits = sectioned.toReversed().map(({ before, after }) => ({ before: after, after: before }));
  const wanted = mergeSections(edits, deck, forced.deck);
  if (sameJson(wanted ?? undefined, forced.deck.sections)) return forced;
  const op: Operation = { type: "setDeckProps", props: { sections: wanted } };
  const next = applyOperation(forced.deck, op).deck;
  const errors = [...semanticChecks(next, undefined, ANY_MODEL)].flat().filter(({ severity }) => severity === "error");
  if (errors.length) return { ...forced, refused: [...new Set([...forced.refused, ...errors])] };
  return { ...forced, operations: [...forced.operations, op], deck: next };
}

/** Where the writes of a change stand when none of it was taken back. */
const everyWrite = (change: AiChange): Standing => change.steps.map(writtenMembers);

/** The slides, the order and the deck that a write changed, which is where it stands once it is committed. */
export function writtenMembers(step: AiChangeStep): ReadonlySet<UnitMember> {
  return new Set(inverseOf(step).members.flatMap((members) => members ?? []));
}

/** Where a change stands after its parts with the given keys, or all of it, were taken back. */
export function standingWithout(change: AiChange, standing: Standing, keys?: readonly string[]): Standing {
  const gone = membersOf(change, keys);
  return standing.map((members) => new Set([...members].filter((member) => gone && !gone.has(member))));
}

/** The members of the parts with the given keys, or undefined for the whole change. */
function membersOf(change: AiChange, keys: readonly string[] | undefined): ReadonlySet<UnitMember> | undefined {
  return keys && new Set(partsOf(change).flatMap((part) => (keys.includes(part.key) ? part.members : [])));
}

/** What undoes the writes of a change where they stand, for the parts that hold one of the members or for all of it. */
function undoing(change: AiChange, standing: Standing, own?: ReadonlySet<UnitMember>): Undoing[] {
  return change.steps.map((step, i) => {
    const { operations, members, needs, elements } = inverseOf(step);
    const belongs = (of: readonly UnitMember[]) => of.some((member) => (!own || own.has(member)) && standing[i]?.has(member));
    const slides = operations.some((op, at) => movesSlides(op) && members[at] && belongs(members[at]));
    return {
      ...step,
      source: step.before,
      operations,
      needs,
      elements,
      picked: (at) => (members[at] ? belongs(members[at]) : slides),
    };
  });
}

/** The edit that takes a change back. */
interface Reversal {
  /** None when nothing of the change is left, or nothing of it can go. */
  operations: Operation[];
  /**
   * Why some of the change would stay in the document, such as a layout that slides of the person use by now. Do not take
   * the change back then, unless a part of it is enough. Empty when all of it goes.
   */
  refused: Diagnostic[];
}

/**
 * The operations that take a change back from the document where it stands, whole or only the parts with the given keys,
 * for one ordinary edit. They keep what others changed since, except where they changed the same content, which returns
 * to what it was before the change. What is gone from the document stays gone, but an image or a layout that nothing
 * used any more comes back with the content that needs it. An image that other content shows by now stays.
 */
export function revertOperations(
  change: AiChange,
  deck: Deck,
  keys?: readonly string[],
  standing: Standing = everyWrite(change),
): Reversal {
  const result = takeBack(undoing(change, standing, membersOf(change, keys)), deck);
  return { operations: sameJson(result.deck, deck) ? [] : result.operations, refused: result.refused };
}

/** The document before the last edit, with the state of the change there. */
interface StateBefore {
  deck: Deck;
  state: ChangeState;
  /** The edit took another change back, which can return the content of this one that the other had changed. */
  tookBack?: boolean;
}

/**
 * What is left of a change in a document, given where it stands. `before` is the state before the last edit, when that
 * edit was neither of this change nor an undo or redo. Then only the parts are worked out that the edit can have moved.
 */
export function changeState(change: AiChange, deck: Deck, standing: Standing = everyWrite(change), before?: StateBefore): ChangeState {
  let stands = standing;
  const parts = partsOf(change).map(({ key, members }): ChangePart => {
    const own = new Set(members);
    const still = standing.some((written) => members.some((member) => written.has(member)));
    const gone = { key, members, applied: false, editedSince: false };
    if (!still) {
      const all = undoing(change, everyWrite(change), own);
      if (!before?.tookBack || !returned(all, before.deck, deck)) return gone;
      stands = change.steps.map(
        (step, i) => new Set([...(stands[i] ?? []), ...[...writtenMembers(step)].filter((member) => own.has(member))]),
      );
    }
    const steps = undoing(change, stands, own);
    const content =
      members.every((member) => member.startsWith("slide:")) && picks(steps, ({ operations }) => operations).every(changesContent);
    const known = still ? before?.state.parts.find((part) => part.key === key) : undefined;
    if (known && untouched(steps, members, content, before!.deck, deck)) return known;
    const taken = (content ? takeSlidesBack(steps, deck, members) : undefined) ?? { ...takeBack(steps, deck), from: deck };
    // What cannot go is still there.
    if (!taken.refused.length && sameJson(taken.deck, taken.from)) return gone;
    // Another part of the change can have written over this one, which does not make it an edit of others.
    const editedSince = taken.edited && (content || takeBack(undoing(change, stands), deck, steps).edited);
    return { key, members, applied: true, editedSince };
  });
  return { standing: stands, parts };
}

/** Whether an edit from `before` to `deck` returned a value that one of the steps wrote. */
const returned = (steps: readonly Undoing[], before: Deck, deck: Deck): boolean =>
  steps.some(({ after, operations, picked }) => keepsValue(after, rebaseOver(after, operations, after, picked).deck, deck, before));

/** What the operations of a part hold, of all of its steps. */
const picks = <T>(steps: readonly Undoing[], of: (step: Undoing) => readonly T[]): T[] =>
  steps.flatMap((step) => of(step).filter((_, at) => step.picked(at)));

/** The settings that follow the order of all the slides. A part that changes only the content of some does not depend on them. */
const ORDER_SETTINGS: ReadonlySet<string> = new Set(["sections", "pageNumbering"]);

/** Whether an edit from `before` to `deck` left alone all that the state of a part depends on, such as typing on another slide. */
function untouched(steps: readonly Undoing[], members: readonly UnitMember[], onlyContent: boolean, before: Deck, deck: Deck): boolean {
  const apart = (name: string) => name === "slides" || (onlyContent && ORDER_SETTINGS.has(name));
  const differs = (name: string) => before[name as keyof Deck] !== deck[name as keyof Deck] && !apart(name);
  if ([before, deck].some((at) => Object.keys(at).some(differs))) return false;
  const [was, is] = [slidesById(before), slidesById(deck)];
  const own = members.flatMap((member) => (member.startsWith("slide:") ? [member.slice("slide:".length)] : []));
  if (own.some((id) => was.get(id) !== is.get(id))) return false;
  // The person can have moved an element of the part to another slide, and a custom element can name one on another.
  const holder = (at: Deck, id: string) => at.slides[locateElement(at, id)?.slideIndex ?? -1];
  if (picks(steps, ({ elements }) => elements).some((ids) => ids.some((id) => holder(before, id) !== holder(deck, id)))) return false;
  if (before.slides.some(refersToOthers) || deck.slides.some(refersToOthers)) return false;
  if (onlyContent) return true;
  // The rest depends on the order of the slides and on the layouts and images that they use. Footers follow their text too.
  const ops = picks(steps, ({ operations }) => operations);
  if (ops.some((op) => op.type === "setDeckProps" && "headerFooter" in op.props)) return false;
  const touchesMasters = ops.some((op) => op.type === "setDeckProps" && ("masters" in op.props || "masterLayouts" in op.props));
  return (
    before.slides.length === deck.slides.length &&
    deck.slides.every((slide, i) => {
      const old = before.slides[i]!;
      if (old === slide) return true;
      if (touchesMasters && (old.masterLayoutId || slide.masterLayoutId)) return false;
      const [needed, needs] = [needsOf(old), needsOf(slide)];
      return old.id === slide.id && needed.size === needs.size && [...needs].every((need) => needed.has(need));
    })
  );
}

const slidesById = memoizeOnSnapshot((deck: Deck) => new Map(deck.slides.map((slide) => [slide.id, slide])));

/** Whether a custom element of the slide can name an element of another slide. */
const refersToOthers = memoizeOnSnapshot((slide: Slide): boolean => {
  let found = false;
  walkElements(slide.elements, (element) => {
    found ||= element.type === "custom" && elementReferences(element).length > 0;
  });
  return found;
});

/**
 * Takes a part back from its slides alone, and gives the document of these slides to compare the result with. A list of
 * changes asks for every part after each edit, and a part that changes only the content of its slides does not depend on
 * the others. Undefined when an operation reaches beyond them.
 */
function takeSlidesBack(steps: readonly Undoing[], deck: Deck, members: readonly UnitMember[]): (TakenBack & { from: Deck }) | undefined {
  const ids = new Set(members.map((member) => member.slice("slide:".length)));
  // The settings are those of the current document throughout, without the ones that follow the order of all slides.
  const { sections: _, pageNumbering: __, ...settings } = deck;
  const slides = (from: Deck): Deck => ({ ...settings, slides: from.slides.filter((slide) => ids.has(slide.id)) });
  // The person can have moved an element of the part to another slide.
  const near = slides(deck);
  for (const id of picks(steps, ({ elements }) => elements).flat())
    if (!locateElement(near, id)) {
      const found = locateElement(deck, id);
      if (found) ids.add(deck.slides[found.slideIndex]!.id);
    }
  const from = slides(deck);
  const focused = steps.map((step) => ({
    source: step.source,
    needs: picks([step], ({ needs }) => needs),
    elements: picks([step], ({ elements }) => elements),
    before: slides(step.before),
    after: slides(step.after),
    operations: picks([step], ({ operations }) => operations),
    picked: () => true,
  }));
  if ([deck, ...focused.flatMap(({ before, after }) => [before, after])].some((at) => at.slides.some(refersToOthers))) return undefined;
  try {
    return { ...takeBack(focused, from), from };
  } catch (error) {
    // An operation reaches beyond the slides, such as an element that came from another one.
    if (error instanceof OperationError) return undefined;
    throw error;
  }
}

const CONTENT: ReadonlySet<Operation["type"]> = new Set([
  "setSlideProps",
  "deleteSlide",
  "insertElement",
  "deleteElement",
  "moveElement",
  "setElementProps",
  "setCustomData",
  "replaceText",
  "formatText",
  "setParagraphProps",
  "setTextBodyProps",
  "insertTableAxis",
  "deleteTableAxis",
  "setTableAxisSize",
]);
const changesContent = (op: Operation) => CONTENT.has(op.type);
