import { sameJson } from "../snapshot.ts";
import { moved } from "./targets.ts";

/**
 * The items of `current` with what differs between `before` and `after`: the items that were removed, added, changed or
 * moved there. An item takes only the properties that differ, so that it keeps what others made of the rest.
 */
export function mergeById<T extends { id: string }>(before: readonly T[], after: readonly T[], current: readonly T[]): T[] {
  const known = new Map(before.map((item) => [item.id, item]));
  const wanted = new Map(after.map((item) => [item.id, item]));
  const merged = current.flatMap((item) => {
    const [was, own] = [known.get(item.id), wanted.get(item.id)];
    if (!own) return was ? [] : [item];
    return was ? [withChanges(item, was, own)] : [item];
  });
  const shared = (list: readonly T[], other: ReadonlyMap<string, T>) => list.flatMap(({ id }) => (other.has(id) ? [id] : []));
  const placed = new Set(moved(shared(before, wanted), shared(after, known)));
  for (const [i, item] of after.entries()) {
    const at = merged.findIndex(({ id }) => id === item.id);
    if (known.has(item.id) ? at < 0 || !placed.has(item.id) : at >= 0) continue;
    const [own] = at < 0 ? [item] : merged.splice(at, 1);
    const previous = after.slice(0, i).findLast(({ id }) => merged.some((other) => other.id === id));
    merged.splice(merged.findIndex(({ id }) => id === previous?.id) + 1, 0, own!);
  }
  return merged;
}

function withChanges<T extends object>(item: T, was: T, own: T): T {
  const values = (value: T) => value as Record<string, unknown>;
  const differs = [...new Set([...Object.keys(was), ...Object.keys(own)])].filter((key) => !sameJson(values(was)[key], values(own)[key]));
  if (!differs.length) return item;
  const next = { ...values(item) };
  for (const key of differs)
    if (values(own)[key] === undefined) delete next[key];
    else next[key] = values(own)[key];
  return next as T;
}
