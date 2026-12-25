// What a person chose for the view, such as which panels are open, which the next document takes over, and where they
// were in a document, which comes back when it opens again.

/** Where the choices are kept. The localStorage of a browser has this form. */
export type ViewStorage = Pick<Storage, "getItem" | "setItem">;

const PREFIX = "ptica.";

/** The localStorage of the page. Reading it throws in a page without an origin of its own. */
export const pageStorage = (doc: Document): ViewStorage => ({
  getItem: (key) => doc.defaultView?.localStorage.getItem(key) ?? null,
  setItem: (key, value) => doc.defaultView?.localStorage.setItem(key, value),
});

export class ViewChoices {
  readonly #storages: readonly ViewStorage[];
  /** What no storage took. It lasts as long as the editor. */
  readonly #unkept = new Map<string, object>();

  /** Keeps choices in each storage, and reads them from the first that has them. */
  constructor(...storages: (ViewStorage | undefined)[]) {
    this.#storages = storages.filter((storage) => storage !== undefined);
  }

  /** The choices kept under a name, or undefined. Another version can have written them, so check each value. */
  read<T>(name: string): Partial<Record<keyof T, unknown>> | undefined {
    const unkept = this.#unkept.get(name);
    if (unkept) return unkept as Partial<Record<keyof T, unknown>>;
    for (const storage of this.#storages)
      try {
        const kept: unknown = JSON.parse(storage.getItem(PREFIX + name) ?? "null");
        if (kept && typeof kept === "object") return kept as Partial<Record<keyof T, unknown>>;
      } catch {}
    return undefined;
  }

  write(name: string, choices: object): void {
    let kept = false;
    for (const storage of this.#storages)
      try {
        storage.setItem(PREFIX + name, JSON.stringify(choices));
        kept = true;
      } catch {}
    if (kept) this.#unkept.delete(name);
    else this.#unkept.set(name, choices);
  }
}
