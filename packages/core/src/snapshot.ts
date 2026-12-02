// 検証済みの JSON 値だけを対象にする。呼び出し元のオブジェクトは凍結しない。
export function copyJson<T>(value: T): T {
  if (Array.isArray(value)) return value.map(copyJson) as T;
  if (value !== null && typeof value === "object") {
    const result: Record<string, unknown> = {};
    for (const key of Object.keys(value)) {
      const child = copyJson((value as Record<string, unknown>)[key]);
      // JSONのキーとしての__proto__も、プロトタイプを変更せず保持する。
      if (key === "__proto__") Object.defineProperty(result, key, { value: child, writable: true, enumerable: true, configurable: true });
      else result[key] = child;
    }
    return result as T;
  }
  return value;
}

/**
 * JSONの値として等しいか。JSON.stringify で書き出した結果が同じ意味になるかを、文字列を作らずに調べる。
 * - オブジェクトのキーの順序は問わない
 * - 値が undefined の項目は、JSONに書き出されないので無いものとみなす
 * - 同じ参照の部分は調べないので、差分の小さい不変文書では速い
 */
export function sameJson(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== "object" || typeof b !== "object" || a === null || b === null) return false;
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) if (!sameJson(a[i], b[i])) return false;
    return true;
  }
  const left = a as Record<string, unknown>,
    right = b as Record<string, unknown>;
  let count = 0;
  for (const key of Object.keys(left)) {
    const value = left[key];
    if (value === undefined) continue;
    count++;
    if (!Object.hasOwn(right, key) || !sameJson(value, right[key])) return false;
  }
  for (const key of Object.keys(right)) if (right[key] !== undefined) count--;
  return count === 0;
}

const snapshots = new WeakSet<object>();

/**
 * Whether freezeSnapshot froze the value and everything in it. Only documents and values with an ID, such as slides,
 * masters, layouts and elements, are recorded; callers ask about nothing else. Recording every nested value made
 * freezing a large document several times slower. A value not recorded only loses the caches keyed by it.
 */
export function isSnapshot(value: object): boolean {
  return snapshots.has(value);
}

/** コピー済みの値と内部で生成した値だけを渡す。外部の浅い凍結値はcopyJsonを先に通す。 */
export function freezeSnapshot<T>(value: T): T {
  if (value !== null && typeof value === "object" && !Object.isFrozen(value)) {
    if (Array.isArray(value)) {
      for (const child of value) freezeSnapshot(child);
    } else {
      for (const key of Object.keys(value)) freezeSnapshot((value as Record<string, unknown>)[key]);
      const record = value as { id?: unknown; slides?: unknown };
      if (typeof record.id === "string" || Array.isArray(record.slides)) snapshots.add(value);
    }
    Object.freeze(value);
  }
  return value;
}
