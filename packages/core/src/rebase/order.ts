import { locateElement } from "../apply.ts";
import type { Operation } from "../drawing-operations.ts";
import type { Deck, SlideElement } from "../drawing-view.ts";
import { sameJson } from "../snapshot.ts";

type Ordered = Extract<Operation, { type: "insertSlide" | "moveSlide" | "insertElement" | "moveElement" }>;

function siblings(deck: Deck, op: Ordered): string[] {
  if (op.type === "insertSlide" || op.type === "moveSlide")
    return deck.slides.filter((s) => op.type !== "moveSlide" || s.id !== op.slideId).map((s) => s.id);
  const parent = op.parentId && locateElement(deck, op.parentId)?.element;
  const list = parent && parent.type === "group" ? parent.children : deck.slides.find((s) => s.id === op.slideId)?.elements;
  return (list ?? []).filter((el) => op.type !== "moveElement" || el.id !== op.elementId).map((el) => el.id);
}

/**
 * Places the proposal's insertions and moves at the latest version: before the next surviving sibling, or after the
 * preceding one and any concurrent insertions. When concurrent moves reordered the siblings, the place stays where the
 * order with each of them holds, if any place does: the order a concurrent change set, or else the proposal's.
 */
export function placer(start: Deck, current: Deck) {
  const [before, after] = [lists(start).out, lists(current).out];
  const positions = new Map<string, [Map<string, number>, Map<string, number>] | null>();
  const at = (owner: string) => {
    if (!positions.has(owner)) {
      const [b, l] = [before.get(owner), after.get(owner)];
      positions.set(owner, b && l ? [new Map(b.map((id, i) => [id, i])), new Map(l.map((id, i) => [id, i]))] : null);
    }
    return positions.get(owner) ?? undefined;
  };
  /** Whether x comes before y at the latest version, when a concurrent change reversed their order. */
  const reversed = (owner: string, x: string, y: string): boolean | undefined => {
    const found = at(owner);
    if (!found) return undefined;
    const [b, l] = found;
    if (!b.has(x) || !b.has(y) || !l.has(x) || !l.has(y)) return undefined;
    const now = l.get(x)! < l.get(y)!;
    return b.get(x)! < b.get(y)! !== now ? now : undefined;
  };
  return (op: Operation, base: Deck, latest: Deck): Operation => {
    if (op.type !== "insertSlide" && op.type !== "moveSlide" && op.type !== "insertElement" && op.type !== "moveElement") return op;
    const id =
      op.type === "insertSlide"
        ? op.slide.id
        : op.type === "moveSlide"
          ? op.slideId
          : op.type === "insertElement"
            ? op.element.id
            : op.elementId;
    const owner = op.type === "insertSlide" || op.type === "moveSlide" ? "" : (op.parentId ?? op.slideId);
    const old = siblings(base, op);
    const now = siblings(latest, op);
    const index = new Map(now.map((sibling, i) => [sibling, i]));
    const startAt = Math.min(op.index, old.length);
    const preceding = new Set(old.slice(0, startAt));
    const following = new Set(old.slice(startAt));
    let lowest = 0;
    let highest = now.length;
    for (const [i, sibling] of now.entries()) {
      const first = reversed(owner, id, sibling) ?? (following.has(sibling) ? true : preceding.has(sibling) ? false : undefined);
      if (first === true) highest = Math.min(highest, i);
      if (first === false) lowest = Math.max(lowest, i + 1);
    }
    const within = (i: number) => ({ ...op, index: lowest <= highest ? Math.min(Math.max(i, lowest), highest) : i });
    for (let i = startAt; i < old.length; i++) {
      const next = index.get(old[i]!);
      if (next !== undefined) return within(next);
    }
    const known = new Set(old);
    for (let i = startAt - 1; i >= 0; i--) {
      const previous = index.get(old[i]!);
      if (previous === undefined) continue;
      let next = previous + 1;
      while (next < now.length && !known.has(now[next]!)) next++;
      return within(next);
    }
    return within(now.length);
  };
}

/**
 * Every ordered list of the deck by the ID of its owner: "" for the slides, a slide for its elements, a group for its
 * children. Each element's place is its slide and its parent.
 */
function lists(deck: Deck) {
  const out = new Map<string, string[]>([["", deck.slides.map((s) => s.id)]]);
  const places = new Map<string, string>();
  const visit = (slide: string, owner: string, list: readonly SlideElement[]) => {
    out.set(
      owner,
      list.map((el) => el.id),
    );
    for (const el of list) {
      places.set(el.id, `${slide}/${owner}`);
      if (el.type === "group") visit(slide, el.id, el.children);
    }
  };
  for (const slide of deck.slides) visit(slide.id, slide.id, slide.elements);
  return { out, places };
}

/**
 * The members of a list that may have moved between two versions, by value: those that some longest sequence in the
 * same order in both versions leaves out. Of two swapped siblings either may have moved, so both count.
 */
function movers(before: readonly string[], after: ReadonlyMap<string, number>): Set<string> {
  const positions = before.map((id) => after.get(id)!);
  const ending = positions.map(() => 1);
  const starting = positions.map(() => 1);
  for (let i = 0; i < positions.length; i++)
    for (let j = 0; j < i; j++) if (positions[j]! < positions[i]!) ending[i] = Math.max(ending[i]!, ending[j]! + 1);
  for (let i = positions.length - 1; i >= 0; i--)
    for (let j = i + 1; j < positions.length; j++)
      if (positions[j]! > positions[i]!) starting[i] = Math.max(starting[i]!, starting[j]! + 1);
  const longest = Math.max(0, ...ending);
  const kept = (i: number) => ending[i]! + starting[i]! - 1 === longest;
  // Every longest sequence takes one member at each length. A member is in all of them when no other can take its place.
  const candidates = new Map<number, number>();
  for (let i = 0; i < positions.length; i++) if (kept(i)) candidates.set(ending[i]!, (candidates.get(ending[i]!) ?? 0) + 1);
  return new Set(before.filter((_, i) => !kept(i) || candidates.get(ending[i]!)! > 1));
}

/**
 * Checks the places in the merged document. An element's place and the order of two siblings are targets like
 * properties: the merged document has the latest value when it changed concurrently, the proposal's value when the
 * proposal changed it, and the value of the proposal's version otherwise. A proposal that takes an element out of a
 * list, by deleting or moving it, changes its order there, which conflicts when the element may have moved
 * concurrently in that list. Only values are compared, so the result does not depend on which operations made them.
 *
 * Returns the IDs whose place the merge would get wrong, with a message, or undefined.
 */
export function placeConflict(base: Deck, latest: Deck, proposed: Deck, merged: Deck): { ids: string[]; message: string } | undefined {
  const [b, l, p, m] = [lists(base), lists(latest), lists(proposed), lists(merged)];
  for (const [id, from] of b.places) {
    const [human, proposal, result] = [l.places.get(id), p.places.get(id), m.places.get(id)];
    if (human === undefined || proposal === undefined || result === undefined) continue;
    const expected = human !== from ? human : proposal;
    if ((human !== from && proposal !== from && human !== proposal) || result !== expected)
      return { ids: [id], message: `The element was moved concurrently: ${id}` };
  }
  for (const [owner, before] of b.out) {
    const [human, proposal, result] = [l.out.get(owner), p.out.get(owner), m.out.get(owner)];
    if (!human) continue;
    const positions = (list: readonly string[] | undefined) => new Map((list ?? []).map((id, i) => [id, i]));
    const [hb, hl, hp, hm] = [positions(before), positions(human), positions(proposal), positions(result)];
    const kept = before.filter((id) => hl.has(id));
    const shared = new Set(kept);
    const sequence = (list: readonly string[] | undefined) => (list ?? []).filter((id) => shared.has(id));
    if ([human, proposal, result].every((list) => sameJson(sequence(list), kept))) continue;
    const moved = movers(kept, hl);
    const removed = kept.find((id) => !hp.has(id) && !hm.has(id) && moved.has(id));
    if (removed !== undefined) return { ids: [removed], message: `The element was moved concurrently: ${removed}` };
    const both = kept.filter((id) => hp.has(id) && hm.has(id));
    for (const [i, x] of both.entries())
      for (const y of both.slice(i + 1)) {
        const order = (at: Map<string, number>) => at.get(x)! < at.get(y)!;
        const [ob, ol, op, om] = [order(hb), order(hl), order(hp), order(hm)];
        if (om !== (ol !== ob ? ol : op)) return { ids: [x, y], message: `The order of ${x} and ${y} was changed concurrently.` };
      }
  }
  return undefined;
}
