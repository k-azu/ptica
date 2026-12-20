import { createEmptyDeck, type Deck, type Operation, rebase } from "@ptica/core/engine";
import { expect, it } from "vitest";
import { moved } from "./rebase/targets.ts";

it("returns the proposal without reading the document when nothing was committed since its base version", () => {
  // Reading the document walked every slide on each move of a drag in a large document.
  const document = new Proxy(createEmptyDeck(), {
    get() {
      throw new Error("The document was read.");
    },
  }) as Deck;
  const operations: Operation[] = [{ type: "deleteSlide", slideId: "s" }];
  expect(rebase(operations, [], document)).toEqual({ ok: true, operations });
});

it("identifies moved items accurately across edge cases and ties", () => {
  expect(moved([], [])).toEqual([]);
  expect(moved(["a"], ["a"])).toEqual([]);
  expect(moved(["a", "b"], ["b", "a"])).toEqual(["b", "a"]);
  expect(moved(["a", "b", "c", "d"], ["a", "c", "b", "d"])).toEqual(["c", "b"]);
  expect(moved(["a", "b", "c", "d"], ["d", "a", "b", "c"])).toEqual(["d"]);
  expect(moved(["a", "b", "c", "d"], ["d", "c", "b", "a"])).toEqual(["d", "c", "b", "a"]);
});

it("keeps the error of the undo as the cause when the concurrent operations are not the history of the document", () => {
  // Undoing the deletion of a slide that the document never had fails.
  const deleted: Operation = { type: "deleteSlide", slideId: "gone" };
  const proposal: Operation[] = [{ type: "setSlideProps", slideId: "s", props: { hidden: true } }];
  expect(() => rebase(proposal, [{ op: deleted, inverse: [deleted] }], createEmptyDeck())).toThrow(
    expect.objectContaining({ code: "invalid-history", cause: expect.objectContaining({ code: "not-found" }) }),
  );
});
