// The parts of a proposal that a person can accept on their own. Each unit holds the operations that change one slide,
// the order of the slides, or the deck. Operations that cannot be separated share a unit: one operation that changes
// two of them, and a change that another one needs to apply, such as a new slide and the layout it uses.

import { applyOperation, OperationError } from "./apply.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, SlideElement } from "./drawing-view.ts";
import { place } from "./rebase/place.ts";
import { changed, dependencies, type Index, index, named, type Target } from "./rebase/targets.ts";

/** What a unit covers: one slide, the order of the slides, or the deck and everything shared by its slides. */
export type UnitMember = `slide:${string}` | "order" | "deck";

export interface ProposalUnit {
  /** Stable key: the members joined with "+", slides first in deck order, then order, then deck. */
  key: string;
  /** The base units merged into this unit. Usually one. */
  members: UnitMember[];
  /** Indexes of the operations in this unit, ascending. */
  operations: number[];
}

/** The keys of the targets that differ between two documents, for comparing what two proposals change. */
export function changedTargets(before: Deck, after: Deck): Set<string> {
  return new Set<string>(changed(index(before), index(after)));
}

/**
 * The units of a proposal: the operations applied to `before`, grouped by what each of them changes.
 * The operations must apply to `before` in order, as a rebased proposal does.
 */
export function proposalUnits(before: Deck, operations: readonly Operation[]): ProposalUnit[] {
  const steps: Index[] = [index(before)];
  let deck = before;
  for (const operation of operations) {
    deck = applyOperation(deck, operation).deck;
    steps.push(index(deck));
  }
  const result = steps.at(-1)!;
  const perOperation = operations.map((_, i) => changed(steps[i]!, steps[i + 1]!));
  const merge = new Merge();
  const assets = assetUnits(
    new Set(perOperation.flatMap((targets) => [...targets].filter((target) => target.startsWith("asset:")))),
    result,
    merge,
  );
  const unitsOf = (target: Target, after: Index, before: Index): UnitMember[] => {
    if (!target.startsWith("asset:")) return baseUnits(target, after, before);
    const asset = assets.get(target);
    return asset ? [asset] : [];
  };

  // One operation that changes targets of two units ties them together, as does a target that changed unit itself,
  // such as an element moved to another slide.
  const touched = perOperation.map((targets, i) => {
    const members = new Set<UnitMember>();
    for (const target of targets) for (const member of unitsOf(target, steps[i + 1]!, steps[i]!)) members.add(member);
    return [...members];
  });
  for (const members of touched) for (const member of members) merge.union(members[0]!, member);

  // A change that another change needs to apply belongs with it, such as a new slide and the new layout it uses.
  const whole = changed(steps[0]!, result);
  for (const target of whole) {
    const members = unitsOf(target, result, steps[0]!);
    if (!members.length) continue;
    for (const dependency of dependencies(target, result)) {
      const required = named(dependency);
      if (required === target || !whole.has(required)) continue;
      for (const other of unitsOf(required, result, steps[0]!)) merge.union(members[0]!, other);
    }
  }

  // A page number, a footer or a date shows only as the deck's setting says, so the slots that a proposal adds or changes
  // with the setting belong with it: one without the other shows nothing, or shows what the setting hides.
  for (const [setting, follows] of SLOT_SETTINGS) {
    if (!whole.has(`deck:${setting}`)) continue;
    for (const target of whole) {
      const holder = result.holders.get(target) ?? steps[0]!.holders.get(target);
      if (holder?.kind !== "element" || !follows(holder.value)) continue;
      for (const member of unitsOf(target, result, steps[0]!)) merge.union("deck", member);
    }
  }

  // An operation that changes nothing, such as one that writes the value a target already has, stays with its
  // neighbors rather than forming a unit of its own.
  const has = (member: UnitMember | undefined) => member !== undefined;
  const representatives = touched.map((members) => (members.length ? merge.find(members[0]!) : undefined));
  for (const [i, member] of representatives.entries())
    if (!member) representatives[i] = representatives.slice(0, i).findLast(has) ?? representatives.slice(i + 1).find(has);

  const positions = slidePositions(before, result.deck);
  const units = new Map<string, { members: Set<UnitMember>; operations: number[] }>();
  const unit = (member: UnitMember) => {
    const key = merge.find(member);
    const found = units.get(key) ?? { members: new Set<UnitMember>(), operations: [] };
    units.set(key, found);
    return found;
  };
  for (const member of merge.members()) unit(member).members.add(member);
  for (const [i, member] of representatives.entries()) if (member) unit(member).operations.push(i);
  const listed = [...units.values()].map(({ members, operations }) => {
    const sorted = [...members].sort((a, b) => memberRank(a, positions) - memberRank(b, positions));
    return { key: sorted.join("+"), members: sorted, operations };
  });
  return listed.sort((a, b) => unitRank(a.members, positions) - unitRank(b.members, positions));
}

/**
 * Joins the units of several lists of operations that share a member, such as those of the steps of one change. The
 * documents are the ones before the first list and after the last. The keys and the order are those of proposalUnits.
 */
export function joinUnits(before: Deck, after: Deck, units: readonly (readonly UnitMember[])[]): Pick<ProposalUnit, "key" | "members">[] {
  const merge = new Merge();
  for (const members of units) for (const member of members) merge.union(members[0]!, member);
  const joined = new Map<UnitMember, UnitMember[]>();
  for (const member of merge.members()) joined.set(merge.find(member), [...(joined.get(merge.find(member)) ?? []), member]);
  const positions = slidePositions(before, after);
  return [...joined.values()]
    .map((list) => {
      const members = list.sort((a, b) => memberRank(a, positions) - memberRank(b, positions));
      return { key: members.join("+"), members };
    })
    .sort((a, b) => unitRank(a.members, positions) - unitRank(b.members, positions));
}

/** The settings of the deck that decide whether a kind of slot shows, with the test for such a slot. */
const SLOT_SETTINGS: readonly (readonly [setting: string, follows: (element: SlideElement) => boolean])[] = [
  ["pageNumbering", (element) => element.type === "shape" && !!element.pageNumber],
  [
    "headerFooter",
    (element) => element.type === "shape" && (element.placeholder?.kind === "footer" || element.placeholder?.kind === "date"),
  ],
];

/**
 * The operations of the chosen units, in their original order, applied to `before` without the others. A slide or an
 * element that one of them inserts or moves keeps the place among its siblings that the whole proposal gave it, so the
 * part lands where the whole proposal showed it. Keys that no unit has are ignored. Fails when the chosen operations
 * cannot keep those places, or cannot apply, without the others.
 */
export function selectUnitOperations(
  before: Deck,
  operations: readonly Operation[],
  units: readonly ProposalUnit[],
  keys: readonly string[],
): { ok: true; operations: Operation[] } | { ok: false; message: string } {
  const chosen = new Set(keys);
  const picked = new Set<number>();
  for (const unit of units) if (chosen.has(unit.key)) for (const i of unit.operations) picked.add(i);
  return selectOperations(before, operations, (i) => picked.has(i));
}

/** The operations that `picked` selects by index, placed as {@link selectUnitOperations} places those of units. */
export function selectOperations(
  before: Deck,
  operations: readonly Operation[],
  picked: (index: number) => boolean,
): { ok: true; operations: Operation[] } | { ok: false; message: string } {
  const selected: Operation[] = [];
  let whole = before;
  let part = before;
  try {
    for (const [i, op] of operations.entries()) {
      whole = applyOperation(whole, op).deck;
      if (!picked(i)) continue;
      const placed = place(op, whole, part);
      if ("conflict" in placed)
        return { ok: false, message: `Operation ${i} cannot keep its place among ${placed.conflict} without the other parts.` };
      part = applyOperation(part, placed).deck;
      selected.push(placed);
    }
  } catch (error) {
    if (!(error instanceof OperationError)) throw error;
    return { ok: false, message: error.message };
  }
  return { ok: true, operations: selected };
}

/**
 * The units of a target that is not an asset, in the document after the change and in the one before it. A target
 * outside the slides, such as a theme or a master, is the deck's. A target that changed slide belongs to both.
 */
function baseUnits(target: Target, after: Index, before: Index): UnitMember[] {
  const split = target.indexOf(":");
  const kind = target.slice(0, split);
  const id = target.slice(split + 1);
  if (kind === "slide") return [`slide:${id}`];
  if (kind === "element") return holders(id, after, before);
  // The children of a slide or of a group belong to the slide that holds them.
  if (kind === "order") return id ? holders(id, after, before) : ["order"];
  return ["deck"];
}

/** The slides that hold an entity in either document, or the deck when neither does. */
function holders(id: string, after: Index, before: Index): UnitMember[] {
  const members = new Set<UnitMember>();
  for (const at of [after, before]) {
    if (at.holders.has(`slide:${id}`)) members.add(`slide:${id}`);
    else {
      const slide = slideOf(id, at);
      if (slide) members.add(slide);
    }
  }
  return members.size ? [...members] : ["deck"];
}

/** The slide that holds an element, following the groups up, or undefined when the document lacks it. */
function slideOf(elementId: string, at: Index): UnitMember | undefined {
  let holder = at.holders.get(`element:${elementId}`);
  if (holder?.kind !== "element") return undefined;
  // A group holds its children, and the chain ends at the slide. Elements of a master or layout have no holder.
  for (let depth = 0; depth <= at.holders.size; depth++) {
    const owner = holder.owner;
    if (at.holders.has(`slide:${owner}`)) return `slide:${owner}`;
    const next = at.holders.get(`element:${owner}`);
    if (next?.kind !== "element") return undefined;
    holder = next;
  }
  return undefined;
}

/**
 * The unit of each asset the proposal changed: the units of the targets that depend on it in the result, merged.
 * An asset that nothing depends on belongs to the deck.
 */
function assetUnits(changedAssets: Set<string>, result: Index, merge: Merge): Map<string, UnitMember> {
  const units = new Map<string, UnitMember>();
  if (!changedAssets.size) return units;
  const dependents = new Map<string, UnitMember[]>();
  for (const target of result.holders.keys()) {
    const required = dependencies(target, result).filter((dependency) => changedAssets.has(dependency));
    if (!required.length) continue;
    const members = baseUnits(target, result, result);
    for (const asset of required) dependents.set(asset, [...(dependents.get(asset) ?? []), ...members]);
  }
  for (const asset of changedAssets) {
    const members = dependents.get(asset) ?? [];
    const first = members[0] ?? "deck";
    for (const member of members) merge.union(first, member);
    units.set(asset, first);
  }
  return units;
}

/** Where each slide sits in the result. A slide the proposal deleted keeps the place it had before it. */
function slidePositions(before: Deck, after: Deck): Map<string, number> {
  const positions = new Map(after.slides.map((slide, i) => [slide.id, i]));
  for (const [i, slide] of before.slides.entries()) if (!positions.has(slide.id)) positions.set(slide.id, i - 0.5);
  return positions;
}

const memberRank = (member: UnitMember, positions: Map<string, number>): number =>
  member === "deck" ? Number.MAX_SAFE_INTEGER : member === "order" ? Number.MAX_SAFE_INTEGER - 1 : (positions.get(member.slice(6)) ?? 0);

/** Units come in the order of the slides they change, then the order of the slides, then the deck. */
const unitRank = (members: UnitMember[], positions: Map<string, number>): number => memberRank(members[0]!, positions);

/** Which base units belong together, as a union-find over their names. */
class Merge {
  readonly #parent = new Map<UnitMember, UnitMember>();

  members(): UnitMember[] {
    return [...this.#parent.keys()];
  }

  find(member: UnitMember): UnitMember {
    let current = member;
    let next = this.#parent.get(current) ?? current;
    while (next !== current) {
      current = next;
      next = this.#parent.get(current) ?? current;
    }
    this.#parent.set(member, current);
    return current;
  }

  union(a: UnitMember, b: UnitMember): void {
    if (!this.#parent.has(a)) this.#parent.set(a, a);
    if (!this.#parent.has(b)) this.#parent.set(b, b);
    const [x, y] = [this.find(a), this.find(b)];
    if (x !== y) this.#parent.set(y, x);
  }
}
