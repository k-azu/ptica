const immutable = new WeakSet<object>();

/**
 * Whether the value and everything in it are frozen, so that text written from it stays valid. A value frozen only at
 * the top can still change inside. The result is remembered for objects, which are checked once.
 */
export function isDeeplyFrozen(value: unknown): boolean {
  if (value === null || typeof value !== "object") return true;
  if (immutable.has(value)) return true;
  if (!Object.isFrozen(value) || !Object.values(value).every(isDeeplyFrozen)) return false;
  immutable.add(value);
  return true;
}
