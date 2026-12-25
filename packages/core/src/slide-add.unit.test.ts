import {
  addSlide,
  addSlideAfter,
  addStandardMaster,
  applyOperation,
  createDeck,
  createEmptyDeck,
  type Deck,
  masterPlaceholder,
  nextSlideLayout,
  type Operation,
  upsertMasterLayout,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const run = (deck: Deck, operations: Operation[]) => operations.reduce((now, op) => applyOperation(now, op).deck, deck);
const layoutId = (deck: Deck, name: string, masterId = "standard") =>
  deck.masterLayouts!.find((layout) => layout.masterId === masterId && layout.name === name)!.id;
/** A layout as an imported title slide has it, under a name that says nothing of it. */
const withTitleLayout = (deck: Deck, masterId = "standard", id = "cover") =>
  run(
    deck,
    upsertMasterLayout(deck, {
      id,
      masterId,
      name: "A",
      background: deck.masters![0]!.background,
      elements: [
        { ...masterPlaceholder(`${id}-title`, "title"), role: "title" },
        { ...masterPlaceholder(`${id}-subtitle`, "body"), role: "subtitle" },
      ],
    }),
  );

it("adds a slide right after another one, with the same layout", () => {
  let deck = createDeck();
  const compare = layoutId(deck, "左右比較");
  deck = run(deck, [...addSlide(deck, "a", 0, compare)]);
  deck = run(deck, addSlide(deck, "b"));
  deck = run(deck, addSlideAfter(deck, "new", "a"));
  expect(deck.slides.map(({ id, masterLayoutId }) => [id, masterLayoutId])).toEqual([
    ["a", compare],
    ["new", compare],
    ["b", deck.defaultMasterLayoutId],
  ]);
});

it("gives the slide after a title slide a title and a text, from the same master", () => {
  let deck = createDeck();
  deck = run(deck, addStandardMaster(deck, "other"));
  deck = withTitleLayout(deck, "other");
  deck = run(deck, addSlide(deck, "a", 0, "cover"));
  expect(nextSlideLayout(deck, "a")).toBe(layoutId(deck, "タイトルと本文", "other"));
});

it("does not take a layout for a title slide because of its name", () => {
  let deck = createDeck();
  const layout = deck.masterLayouts!.find(({ name }) => name === "左右比較")!;
  deck = run(deck, upsertMasterLayout(deck, { ...layout, name: "タイトル スライド" }));
  deck = run(deck, addSlide(deck, "a", 0, layout.id));
  expect(nextSlideLayout(deck, "a")).toBe(layout.id);
});

it("falls back to the default layout, also after a title slide whose master has no layout for text", () => {
  let deck = createDeck();
  expect(nextSlideLayout(deck, null)).toBe(deck.defaultMasterLayoutId);
  deck = run(deck, [{ type: "setDeckProps", props: { masters: [...deck.masters!, { ...deck.masters![0]!, id: "bare", elements: [] }] } }]);
  deck = withTitleLayout(deck, "bare");
  deck = run(deck, addSlide(deck, "a", 0, "cover"));
  expect(nextSlideLayout(deck, "a")).toBe(deck.defaultMasterLayoutId);
});

it("adds an empty slide at the end of a document without layouts", () => {
  let deck = createEmptyDeck();
  deck = run(deck, addSlideAfter(deck, "a", null));
  deck = run(deck, addSlideAfter(deck, "b", null));
  expect(deck.slides.map(({ id, elements }) => [id, elements])).toEqual([
    ["a", []],
    ["b", []],
  ]);
});
