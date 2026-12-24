// What a person chose for the view, such as which panels are open, which the next document takes over.

/** Where the choices are kept. The localStorage of a browser has this form. */
export type ViewStorage = Pick<Storage, "getItem" | "setItem">;

const PREFIX = "ptica.";

export class ViewChoices {
  readonly #storage: () => ViewStorage | undefined;

  constructor(doc: Document, storage?: ViewStorage) {
    // A page without an origin of its own throws when it reads localStorage.
    this.#storage = () => storage ?? doc.defaultView?.localStorage;
  }

  /** The choices kept under a name, or undefined. Another version can have written them, so check each value. */
  read<T>(name: string): Partial<Record<keyof T, unknown>> | undefined {
    try {
      const kept: unknown = JSON.parse(this.#storage()?.getItem(PREFIX + name) ?? "null");
      return kept && typeof kept === "object" ? (kept as Partial<Record<keyof T, unknown>>) : undefined;
    } catch {
      return undefined;
    }
  }

  /** Where nothing can be kept, the choices last as long as the document is open. */
  write(name: string, choices: object): void {
    try {
      this.#storage()?.setItem(PREFIX + name, JSON.stringify(choices));
    } catch {}
  }
}
