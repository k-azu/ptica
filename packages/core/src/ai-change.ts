// What an agent changed for one request, and taking it back. A change goes into the document as ordinary edits, and
// taking it back is an ordinary edit too. The document tells what is left of a change, except where others changed the
// same content: there it does not tell a change that was edited from one that was taken back and edited then. So the
// caller keeps where each write stands (Standing): a write stands from its commit, until it is taken back or undone.

import { applyOperation, locateElement, OperationError } from "./apply.ts";
import { surfaceAssetIds } from "./asset-references.ts";
import { type ChangeUnit, changeUnits, joinUnits, type UnitMember } from "./change-units.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, MasterLayout, Slide, SlideMaster, TextBody } from "./drawing-view.ts";
import { elementIds, elementReferences, walkElements } from "./element-traits.ts";
import { pageNumberElement } from "./page-numbering.ts";
import { rebaseOver } from "./rebase-over.ts";
import { mergeSections } from "./sections.ts";
import { memoizeOnSnapshot, sameJson } from "./snapshot.ts";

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
    latest = applyOperation(before, op).deck;
    // What the step itself removed, its own operations bring back.
    needs.push(new Set([...newNeeds(before, latest)].filter((need) => has(step.after, need))));
    const removed = mastersOf(before).filter((need) => !has(latest, need));
    frees.push(new Set([...newNeeds(latest, before), ...removed].filter((need) => !need.startsWith("asset:"))));
    elements.push(elementsOf(op, before));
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
  return sameJson(withoutText(element.text), withoutText(op.props.text));
}

const withoutText = (body: TextBody): TextBody => ({
  ...body,
  paragraphs: body.paragraphs.map((p) => ({
    ...p,
    inlines: p.inlines.map((inline) => (inline.type === "text" ? { ...inline, text: "" } : inline)),
  })),
});

const withoutNumber = memoizeOnSnapshot((slide: Slide): Slide => {
  const slot = pageNumberElement(slide);
  const { text } = slot ?? {};
  return text ? { ...slide, elements: slide.elements.map((el) => (el === slot ? { ...slot, text: withoutText(text) } : el)) } : slide;
});

/** The document as the comparison of two people's edits needs it: the page numbers follow the order of the slides. */
const withoutNumbers = (deck: Deck): Deck =>
  deck.slides.some((slide) => withoutNumber(slide) !== slide) ? { ...deck, slides: deck.slides.map(withoutNumber) } : deck;

/**
 * The document with the sections of `start`, where they differ only by the slides that came or went. The editor writes
 * the sections again for those, which is no edit of a section.
 */
function withSectionsOf(start: Deck, deck: Deck): Deck {
  if (!start.sections || !deck.sections || start.sections === deck.sections) return deck;
  const [was, is] = [slidesById(start), slidesById(deck)];
  const own = ({ sections }: Deck) =>
    sections!.map((section) => ({ ...section, slideIds: section.slideIds.filter((id) => was.has(id) && is.has(id)).sort() }));
  return sameJson(own(start), own(deck)) ? { ...deck, sections: start.sections } : deck;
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
  before: Deck;
  after: Deck;
  operations: readonly Operation[];
  picked: (index: number) => boolean;
  /** The operation that keeps the sections in step with the slides. */
  follows: (index: number) => boolean;
}
interface TakenBack {
  operations: Operation[];
  deck: Deck;
  /** The operations did not fit the document as they were. */
  conflict: boolean;
  /**
   * Others changed the same content. The sections alone and the page numbers do not count, which the editor writes again
   * for every slide that comes, goes or moves.
   */
  edited: boolean;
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
      let result = undo(missing);
      if (missing.size) {
        // An operation whose own target is gone needs nothing any more.
        const used = new Set([...surfaces(result.deck).flatMap((surface) => [...needsOf(surface)]), ...defaultLayout(result.deck)]);
        const needed = new Set([...missing].filter((need) => used.has(need)));
        if (needed.size < missing.size) result = undo(needed);
      }
      if (result.conflict && !edited) {
        const content = (at: number) => part[i]!.picked(at) && !step.follows(at);
        const start = withoutNumbers(result.start);
        const base = withSectionsOf(start, withoutNumbers(result.base));
        const same = start === result.start && base === result.base && step.operations.every((_, at) => step.picked(at) === content(at));
        edited = same || rebaseOver(start, step.operations, base, content).conflict;
      }
      operations.push(...result.operations);
      latest = result.deck;
      conflict ||= result.conflict;
    }
    return { operations, deck: latest, conflict, edited };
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
  const op: Operation = { type: "setDeckProps", props: { sections: mergeSections(edits, deck, forced.deck) } };
  return { ...forced, operations: [...forced.operations, op], deck: applyOperation(forced.deck, op).deck };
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
    const { operations, members, needs } = inverseOf(step);
    const belongs = (of: readonly UnitMember[]) => of.some((member) => (!own || own.has(member)) && standing[i]?.has(member));
    const slides = operations.some((op, at) => movesSlides(op) && members[at] && belongs(members[at]));
    return {
      ...step,
      source: step.before,
      operations,
      needs,
      picked: (at) => (members[at] ? belongs(members[at]) : slides),
      follows: (at) => !members[at],
    };
  });
}

/**
 * The operations that take a change back from the document where it stands, whole or only the parts with the given keys,
 * for one ordinary edit. They keep what others changed since, except where they changed the same content, which returns
 * to what it was before the change. What is gone from the document stays gone, but an image or a layout that nothing
 * used any more comes back with the content that needs it. None when nothing of the change is left.
 */
export function revertOperations(
  change: AiChange,
  deck: Deck,
  keys?: readonly string[],
  standing: Standing = everyWrite(change),
): Operation[] {
  const result = takeBack(undoing(change, standing, membersOf(change, keys)), deck);
  return sameJson(result.deck, deck) ? [] : result.operations;
}

/**
 * What is left of a change in a document, given where it stands. `before` is the state before the last edit, when that edit
 * was neither of this change nor an undo or redo. Then only the parts are worked out whose slides changed, and a part
 * that does not stand counts again once the document has exactly what the change made, such as when a newer change over
 * it is taken back.
 */
export function changeState(
  change: AiChange,
  deck: Deck,
  standing: Standing = everyWrite(change),
  before?: { deck: Deck; state: ChangeState },
): ChangeState {
  let stands = standing;
  const parts = partsOf(change).map(({ key, members }): ChangePart => {
    const own = new Set(members);
    const still = standing.some((written) => members.some((member) => written.has(member)));
    const known = before?.state.parts.find((part) => part.key === key);
    const gone = { key, members, applied: false, editedSince: false };
    if (!still && !before) return gone;
    const steps = undoing(change, still ? standing : everyWrite(change), own);
    const content = contentOf(steps, members);
    if (known && content && sameSlides(content, members, before!.deck, deck)) return known;
    const {
      deck: without,
      edited,
      from,
    } = (content && takeSlidesBack(steps, content, deck, members)) ?? {
      ...takeBack(steps, deck),
      from: deck,
    };
    if (sameJson(without, from) || (!still && edited)) return gone;
    if (!still)
      stands = change.steps.map(
        (step, i) => new Set([...(stands[i] ?? []), ...[...writtenMembers(step)].filter((member) => own.has(member))]),
      );
    // Another part of the change can have written over this one, which does not make it an edit of others.
    const editedSince = edited && (!!content || !still || takeBack(undoing(change, standing), deck, steps).edited);
    return { key, members, applied: true, editedSince };
  });
  return { standing: stands, parts };
}

/** The operations of each step for a part that changes only the content of its slides. Undefined for any other part. */
function contentOf(steps: readonly Undoing[], members: readonly UnitMember[]): Operation[][] | undefined {
  if (members.some((member) => !member.startsWith("slide:"))) return undefined;
  const own = steps.map((step) => step.operations.filter((_, at) => step.picked(at)));
  return own.every((operations) => operations.every(changesContent)) ? own : undefined;
}

/** Whether an edit left the slides of a part alone, and what the deck gives them. */
function sameSlides(own: readonly Operation[][], members: readonly UnitMember[], before: Deck, deck: Deck): boolean {
  const { slides: _, sections: __, pageNumbering: ___, headerFooter: ____, ...settings } = deck;
  if (Object.entries(settings).some(([key, value]) => before[key as keyof Deck] !== value)) return false;
  const [was, is] = [slidesById(before), slidesById(deck)];
  const slides = members.map((member) => is.get(member.slice("slide:".length)));
  if (members.some((member, i) => was.get(member.slice("slide:".length)) !== slides[i])) return false;
  // An element that the person moved to another slide changes there, and so does one that a slide names on another.
  const near = { ...deck, slides: slides.filter((slide) => slide !== undefined) };
  if (near.slides.some(refersToOthers)) return false;
  return own.flat().every((op) => !("elementId" in op) || locateElement(near, op.elementId) !== undefined);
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
 * changes asks for every part after each edit, and a part that changes only the content of its slides (contentOf) does
 * not depend on the others. Undefined when an operation reaches beyond them.
 */
function takeSlidesBack(
  steps: readonly Undoing[],
  own: readonly Operation[][],
  deck: Deck,
  members: readonly UnitMember[],
): (TakenBack & { from: Deck }) | undefined {
  const ids = new Set(members.map((member) => member.slice("slide:".length)));
  // The settings are those of the current document throughout, without the ones that speak of all slides.
  const { sections: _, pageNumbering: __, headerFooter: ___, ...settings } = deck;
  const slides = (from: Deck): Deck => ({ ...settings, slides: from.slides.filter((slide) => ids.has(slide.id)) });
  // The person can have moved an element of the part to another slide.
  const near = slides(deck);
  for (const op of own.flat())
    if ("elementId" in op && !locateElement(near, op.elementId)) {
      const found = locateElement(deck, op.elementId);
      if (found) ids.add(deck.slides[found.slideIndex]!.id);
    }
  const from = slides(deck);
  const focused = steps.map((step, i) => ({
    source: step.source,
    needs: step.needs.filter((_, at) => step.picked(at)),
    before: slides(step.before),
    after: slides(step.after),
    operations: own[i]!,
    picked: () => true,
    follows: () => false,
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
