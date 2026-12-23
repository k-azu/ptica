// Compares three versions of a document value by value: one property of an element, a slide, a layout or a setting, one
// cell of a table, or the order of two siblings. rebaseFrom compares whole targets, which is what a merge needs. Here
// two edits of one element that change different properties of it stay apart.

import type { Deck } from "../drawing-view.ts";
import { isNewHeaderFooter } from "../header-footer.ts";
import { isNewPageNumber, withoutNumber } from "../page-numbering.ts";
import { sectionOwners } from "../sections.ts";
import { sameJson } from "../snapshot.ts";
import { type Index, index, type Target } from "./targets.ts";

/**
 * Whether an edit that leads from `current` to `next` takes away what others changed since `start`: a value that differs
 * between `start` and `current` and that `next` does not keep. What the editor writes by itself does not count: the page
 * numbers, the footers and dates of new slides, and the sections that new slides fall into.
 */
export function overwrites(start: Deck, current: Deck, next: Deck): boolean {
  if (start === current || current === next) return false;
  const [a, b, c] = [index(start), index(current), index(next)];
  for (const target of targetsOf(a, b, c)) {
    if (unchanged(target, b, c) || unchanged(target, a, b)) continue;
    const holder = b.holders.get(target);
    if (holder?.kind === "element" && !a.holders.has(target) && madeByEditor(b, holder)) continue;
    if (replaced(contentOf(a, target), contentOf(b, target), contentOf(c, target))) return true;
  }
  for (const [target, order] of b.orders) if (reordered(a.orders.get(target), order, c.orders.get(target))) return true;
  for (const list of ["sections", "masters", "masterLayouts"] as const) {
    const [was, is, will] = [start, current, next].map((deck) => deck[list]?.map(({ id }) => id));
    if (reordered(was, is, will)) return true;
  }
  const [was, is, will] = [start, current, next].map(sectionOwners);
  return [...is!.keys()].some(
    (id) => a.holders.has(`slide:${id}`) && c.holders.has(`slide:${id}`) && replaced(was!.get(id), is!.get(id), will!.get(id)),
  );
}

/**
 * Whether `now` holds a value as it was before an edit that leads from `before` to `after` and changes it. With `since`,
 * only what changed from there to `now` counts.
 */
export function keepsValue(before: Deck, after: Deck, now: Deck, since?: Deck): boolean {
  const [a, b, c] = [index(before), index(after), index(now)];
  const d = since && index(since);
  if (
    [...targetsOf(a, b)].some(
      (target) =>
        !unchanged(target, a, b) &&
        !(d && unchanged(target, c, d)) &&
        kept(contentOf(a, target), contentOf(b, target), contentOf(c, target)),
    )
  )
    return true;
  for (const [target, order] of a.orders)
    if (keptOrder(order, b.orders.get(target), c.orders.get(target), d?.orders.get(target))) return true;
  const [was, is, will, prev] = [before, after, now, since].map((deck) => (deck ? sectionOwners(deck) : undefined));
  return [...was!.keys()].some(
    (id) => was!.get(id) !== is!.get(id) && !(prev && will!.get(id) === prev.get(id)) && kept(was!.get(id), is!.get(id), will!.get(id)),
  );
}

const targetsOf = (...at: Index[]) => new Set(at.flatMap(({ holders }) => [...holders.keys()]));

/** The documents share what did not change, which is most of them. */
function unchanged(target: Target, a: Index, b: Index): boolean {
  const [x, y] = [a.holders.get(target), b.holders.get(target)];
  return x?.value === y?.value && placeOf(x) === placeOf(y);
}

type Holder = Index["holders"] extends Map<Target, infer H> ? H : never;
const placeOf = (holder: Holder | undefined) => (holder?.kind === "element" ? holder.owner : undefined);

/** The value of a target without what other targets hold. */
function contentOf(at: Index, target: Target): unknown {
  // The masters and the layouts are targets of their own.
  if (target === "deck:masters" || target === "deck:masterLayouts") return undefined;
  const holder = at.holders.get(target);
  switch (holder?.kind) {
    case "element": {
      const { value, owner } = holder;
      const number = value.type === "shape" && value.pageNumber && value.text;
      return { ...value, children: undefined, ...(number ? { text: withoutNumber(number) } : {}), place: owner };
    }
    case "slide":
      return { ...holder.value, elements: undefined };
    case "section":
      return { ...holder.value, slideIds: undefined };
    default:
      return holder?.value;
  }
}

/** Whether the element is the page number, the footer or the date that the editor gave a slide. */
function madeByEditor({ deck, holders }: Index, { value: element, owner }: Extract<Holder, { kind: "element" }>): boolean {
  const slide = holders.get(`slide:${owner}`);
  if (element.type !== "shape" || slide?.kind !== "slide") return false;
  return isNewPageNumber(deck, slide.value, element) || isNewHeaderFooter(deck, slide.value, element);
}

function replaced(was: unknown, is: unknown, will: unknown): boolean {
  if (sameJson(was, is) || sameJson(is, will)) return false;
  const parts = partsOf(was, is, will);
  return !parts || parts.values.some((each) => replaced(...each)) || (!!parts.orders && reordered(...parts.orders));
}

function kept(before: unknown, after: unknown, now: unknown): boolean {
  if (sameJson(before, after)) return false;
  // What the edit removes is there as long as anything of it is.
  if (after === undefined) return now !== undefined;
  if (sameJson(before, now)) return true;
  return !!partsOf(before, after, now)?.values.some((each) => kept(...each));
}

type Values = Record<string, unknown>;
type Order = readonly string[] | undefined;
/** The same part of three versions. */
type Versions<T = unknown> = [T, T, T];

/**
 * The parts of three versions of an object or a list. The items of a list go by their IDs where they have one, with their
 * orders, and by their places in lists of one length. Undefined for anything else, which counts as one value.
 */
function partsOf(...versions: Versions): { values: Versions[]; orders?: Versions<Order> } | undefined {
  const byKey = (a: object, b: object, c: object) =>
    [...new Set([a, b, c].flatMap(Object.keys))].map((key): Versions => [(a as Values)[key], (b as Values)[key], (c as Values)[key]]);
  if (all(versions, isRecord)) return { values: byKey(...versions) };
  if (!all(versions, isList)) return undefined;
  if (!all(versions, isIdentified))
    return versions.every((list) => list.length === versions[0].length) ? { values: byKey(...versions) } : undefined;
  const [a, b, c] = versions;
  const items = (list: readonly Identified[]) => Object.fromEntries(list.map((item) => [item.id, item]));
  const ids = (list: readonly Identified[]) => list.map(({ id }) => id);
  return { values: byKey(items(a), items(b), items(c)), orders: [ids(a), ids(b), ids(c)] };
}

type Identified = { id: string };
const all = <T>(versions: Versions, is: (value: unknown) => value is T): versions is Versions<T> => versions.every(is);
const isRecord = (value: unknown): value is Values => typeof value === "object" && value !== null && !Array.isArray(value);
const isList = (value: unknown): value is readonly unknown[] => Array.isArray(value);
const isIdentified = (value: unknown): value is readonly Identified[] =>
  isList(value) && value.every((item) => isRecord(item) && typeof item.id === "string");

/** Whether two members that all three orders have changed places from the first to the second, and back to the third. */
function reordered(was: Order, is: Order, will: Order): boolean {
  if (!was || !is || !will) return false;
  const [before, after] = [was, will].map((order) => new Map(order.map((id, i) => [id, i])));
  const shared = is.filter((id) => before!.has(id) && after!.has(id));
  const rises = (at: Map<string, number>) => shared.every((id, i) => !i || at.get(shared[i - 1]!)! < at.get(id)!);
  if (rises(before!) || rises(after!)) return false;
  return shared.some((id, i) =>
    shared.slice(i + 1).some((later) => before!.get(id)! > before!.get(later)! && after!.get(id)! > after!.get(later)!),
  );
}

/** Whether two shared members that changed order from `before` to `after` hold the `before` order in `now` (and changed since `since`). */
function keptOrder(before: Order, after: Order, now: Order, since?: Order): boolean {
  if (!before || !after || !now) return false;
  const [afterAt, nowAt, sinceAt] = [after, now, since].map((order) => order && new Map(order.map((id, i) => [id, i])));
  const shared = before.filter((id) => afterAt!.has(id) && nowAt!.has(id));
  for (let i = 0; i < shared.length; i++)
    for (let j = i + 1; j < shared.length; j++) {
      const [x, y] = [shared[i]!, shared[j]!];
      if (afterAt!.get(x)! <= afterAt!.get(y)! || nowAt!.get(x)! >= nowAt!.get(y)!) continue;
      if (sinceAt?.has(x) && sinceAt.has(y) && sinceAt.get(x)! < sinceAt.get(y)!) continue;
      return true;
    }
  return false;
}
