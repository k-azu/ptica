import { OperationError } from "./apply.ts";

/**
 * Keeps the validation and derivation hooks of an editor from reentering it. The editor runs each hook through run,
 * and each public method that edits the document or runs hooks calls assertOutside first. Runs can nest: the guard
 * stays up until the outermost run ends, and a reentry inside fails that run even when a hook catches the error.
 */
export class HookGuard {
  #depth = 0;
  #reentered = false;

  assertOutside(): void {
    if (this.#depth === 0) return;
    this.#reentered = true;
    throw new OperationError("hook-reentry", "Validation and derivation hooks cannot reenter the same editor.");
  }

  run<T>(callback: () => T): T {
    if (this.#depth === 0) this.#reentered = false;
    this.#depth++;
    try {
      const result = callback();
      if (this.#reentered) throw new OperationError("hook-reentry", "Rejected a reentrant validation or derivation hook.");
      return result;
    } finally {
      this.#depth--;
    }
  }
}
