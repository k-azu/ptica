import { describe, expect, it } from "vitest";
import { CanvasStore } from "./canvas-store.ts";

/** A store of a number that normalizes to at most 10 and records what it was asked to do. */
function counter(options: { flush?: (store: CanvasStore<number>) => boolean } = {}) {
  const log: string[] = [];
  const store: CanvasStore<number> = new CanvasStore(0, {
    normalize: (model) => Math.min(model, 10),
    changed: (previous, next) => log.push(`changed ${previous}->${next}`),
    flush: () => {
      log.push(`flush ${store.model}`);
      return options.flush?.(store) ?? true;
    },
  });
  return { store, log };
}

describe("CanvasStore", () => {
  it("normalizes each change at once and shows it", () => {
    const { store, log } = counter();
    store.update(() => 20);
    expect(store.model).toBe(10);
    expect(log).toEqual(["changed 0->10", "flush 10"]);
  });

  it("does not show a transition that changes nothing", () => {
    const { store, log } = counter();
    store.update((model) => model);
    store.update(() => 0);
    expect(log).toEqual([]);
  });

  it("shows the final state of nested batches once, after the outermost one", () => {
    const { store, log } = counter();
    store.batch(() => {
      store.update(() => 1);
      store.batch(() => store.update(() => 2));
      expect(store.busy).toBe(true);
      store.invalidate();
    });
    expect(log).toEqual(["changed 0->1", "changed 1->2", "flush 2"]);
    expect(store.busy).toBe(false);
  });

  it("shows what changed before an error in a batch, and lets the error through", () => {
    const { store, log } = counter();
    expect(() =>
      store.batch(() => {
        store.update(() => 3);
        throw new Error("failed");
      }),
    ).toThrow("failed");
    expect(log).toEqual(["changed 0->3", "flush 3"]);
  });

  it("shows a change made while it is shown in a round of its own", () => {
    let rounds = 0;
    const { store, log } = counter({
      flush: (store) => {
        if (rounds++ === 0) store.update(() => 5);
        return true;
      },
    });
    store.update(() => 4);
    expect(log).toEqual(["changed 0->4", "flush 4", "changed 4->5", "flush 5"]);
  });

  it("waits while it cannot show the state, until it is invalidated again", () => {
    let ready = false;
    const { store, log } = counter({ flush: () => ready });
    store.update(() => 6);
    store.update(() => 7);
    expect(log).toEqual(["changed 0->6", "flush 6", "changed 6->7", "flush 7"]);
    ready = true;
    store.invalidate();
    expect(log.at(-1)).toBe("flush 7");
    log.length = 0;
    store.invalidate();
    expect(log).toEqual(["flush 7"]);
  });
});
