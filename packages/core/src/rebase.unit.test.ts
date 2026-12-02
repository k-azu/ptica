import { expect, it } from "vitest";
import { createEmptyDeck, type Deck, type Operation, rebase } from "./index.ts";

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
