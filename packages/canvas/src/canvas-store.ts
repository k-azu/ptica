// Holds the canvas state and decides when to show it. A change is normalized as soon as it is made, so a read right
// after it never sees an element or a mode that is gone. Drawing and notifying wait until the outermost batch ends,
// so that one call or one event shows only its final state.

export interface CanvasStoreHooks<M> {
  /** Brings a new state in line with the documents. Returns the same object when nothing changes. */
  normalize(model: M): M;
  /** Called right after each change of the state, before anything is drawn, to release what the change ended. */
  changed(previous: M, next: M): void;
  /**
   * Shows the state and notifies. Returns false when it cannot show it yet, as while text is being composed: the store
   * then waits until invalidate is called again.
   */
  flush(): boolean;
}

export class CanvasStore<M> {
  #model: M;
  #depth = 0;
  #dirty = false;
  #flushing = false;
  readonly #hooks: CanvasStoreHooks<M>;

  constructor(model: M, hooks: CanvasStoreHooks<M>) {
    this.#model = model;
    this.#hooks = hooks;
  }

  get model(): M {
    return this.#model;
  }

  /** Whether a batch or a flush is in progress. */
  get busy(): boolean {
    return this.#depth > 0 || this.#flushing;
  }

  /** Applies a transition and normalizes the result at once. */
  update(transition: (model: M) => M): void {
    const previous = this.#model;
    const next = this.#hooks.normalize(transition(previous));
    if (next !== previous) {
      this.#model = next;
      this.#dirty = true;
      this.#hooks.changed(previous, next);
    }
    this.#flushIfIdle();
  }

  /** Normalizes the current state again, after the documents changed. */
  renormalize(): void {
    this.update((model) => model);
  }

  /** Marks what is shown as out of date without a change of the state, as after a change of the document. */
  invalidate(): void {
    this.#dirty = true;
    this.#flushIfIdle();
  }

  /**
   * Runs changes as one. Only the outermost batch shows the result, once, even when run throws: what changed before
   * the error is still shown. run must not be asynchronous.
   */
  batch<T>(run: () => T): T {
    this.#depth++;
    try {
      return run();
    } finally {
      this.#depth--;
      this.#flushIfIdle();
    }
  }

  #flushIfIdle(): void {
    if (this.#depth > 0 || this.#flushing) return;
    this.#flushing = true;
    try {
      // A listener may change the state while it is notified. Show that change in a round of its own after every
      // listener has had the round before.
      while (this.#dirty) {
        this.#dirty = false;
        if (!this.#hooks.flush()) {
          this.#dirty = true;
          break;
        }
      }
    } finally {
      this.#flushing = false;
    }
  }
}
