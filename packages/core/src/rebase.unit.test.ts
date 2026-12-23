import { applyOperation, createEmptyDeck, createSlide, type Deck, type Operation, rebase, rebaseFrom } from "@ptica/core/engine";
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

it("rebases operations written on a document that no version had, such as that of a view with edits of its own", () => {
  const current = createEmptyDeck();
  current.slides.push(createSlide("s1"), createSlide("s2"));
  // The operations were written on a document with a new slide n1, which the current one never got.
  const start = applyOperation(current, { type: "insertSlide", index: 1, slide: createSlide("n1") }).deck;
  const after: Operation = { type: "insertSlide", index: 2, slide: createSlide("n2") };
  const rebased = rebaseFrom(start, [after], current);
  expect(rebased).toEqual({ ok: true, operations: [{ ...after, index: 1 }] });
  // Operations that change what differs between the two documents conflict.
  const notes: Operation = { type: "setSlideProps", slideId: "n1", props: { notes: "on n1" } };
  expect(rebaseFrom(start, [notes], current)).toMatchObject({ ok: false, conflicts: [{ code: "target-deleted", target: "slide:n1" }] });
});
