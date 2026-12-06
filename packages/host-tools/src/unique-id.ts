// Random IDs for the elements that the host tools create.

// Node.js and browsers have the Web Crypto API, but browsers offer randomUUID only on secure pages (HTTPS or localhost).
// getRandomValues works on every page. The package compiles without the DOM types, so only these methods are declared.
declare const crypto: { randomUUID?: () => string; getRandomValues<T extends Uint8Array>(array: T): T };

/** A random ID of 32 hexadecimal digits or a UUID, unique for every call. */
export function uniqueId(): string {
  return (
    crypto.randomUUID?.() ?? Array.from(crypto.getRandomValues(new Uint8Array(16)), (byte) => byte.toString(16).padStart(2, "0")).join("")
  );
}
