import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  duplicateSlide,
  duplicateSlides,
  Editor,
  insertTemplateSlide,
  linkAt,
  type Operation,
  type TextLink,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

const linked = (slideId: string, ...links: TextLink[]) =>
  createSlide(slideId, [
    createTextBox(
      `box-${slideId}`,
      createFrame(0, 0, 1000000, 1000000),
      createTextBody([createParagraph(links.map((link) => createTextRun("行き先", { link })))]),
    ),
  ]);
const deckOf = (...slides: Deck["slides"]): Deck => ({ ...createEmptyDeck(), slides });
const linksOf = (deck: Deck, index: number) => {
  const box = deck.slides[index]!.elements[0]!;
  if (box.type !== "shape") throw new Error("not a text box");
  return box.text!.paragraphs[0]!.inlines.map((inline) => inline.style.link);
};
const apply = (deck: Deck, operations: Operation[]) => {
  const editor = new Editor(deck);
  expect(editor.transact({ operations })).toMatchObject({ ok: true });
  return editor;
};

it("finds the whole link at a position, across formats but not across paragraphs", () => {
  const link = { slideId: "a" };
  const body = createTextBody([
    createParagraph([createTextRun("前"), createTextRun("太", { link, bold: true }), createTextRun("字", { link }), createTextRun("後")]),
    createParagraph([createTextRun("次", { link })]),
  ]);
  expect(linkAt(body, 0)).toBeUndefined();
  for (const position of [1, 2, 3]) expect(linkAt(body, position)).toEqual({ link, from: 1, to: 3 });
  expect(linkAt(body, 4)).toBeUndefined();
  expect(linkAt(body, 5)).toEqual({ link, from: 5, to: 6 });
});

it("points the links of copied slides at the copies, and leaves those to other slides", () => {
  const url = { url: "https://example.com/" };
  const deck = deckOf(
    linked("a", { slideId: "a" }, { slideId: "b" }, { slideId: "c" }, url),
    linked("b", { slideId: "a" }),
    linked("c", { slideId: "a" }),
  );
  const one = apply(deck, duplicateSlide(deck, "a")).deck;
  expect(linksOf(one, 1)).toEqual([{ slideId: one.slides[1]!.id }, { slideId: "b" }, { slideId: "c" }, url]);
  const two = apply(deck, duplicateSlides(deck, ["a", "b"])).deck;
  const copies = two.slides.filter(({ id }) => !["a", "b", "c"].includes(id));
  const [a, b] = copies.map(({ id }) => id);
  expect(linksOf(two, two.slides.indexOf(copies[0]!))).toEqual([{ slideId: a }, { slideId: b }, { slideId: "c" }, url]);
  expect(linksOf(two, two.slides.indexOf(copies[1]!))).toEqual([{ slideId: a }]);
});

it("drops the links to slides that a template does not insert, and keeps the text", () => {
  const template = deckOf(linked("a", { slideId: "a" }, { slideId: "b" }), linked("b", { slideId: "a" }));
  const deck = deckOf(linked("a", { slideId: "a" }));
  const { operations } = insertTemplateSlide(deck, template, "a", "new", 1);
  const inserted = apply(deck, operations).deck;
  expect(linksOf(inserted, 1)).toEqual([{ slideId: "new" }, undefined]);
});

it("keeps the link to a slide that is deleted, so that undo brings it back", () => {
  const editor = apply(deckOf(linked("a", { slideId: "b" }), createSlide("b")), [{ type: "deleteSlide", slideId: "b" }]);
  expect(linksOf(editor.deck, 0)).toEqual([{ slideId: "b" }]);
  const before = editor.deck;
  editor.undo();
  expect(editor.deck.slides).toHaveLength(2);
  expect(linksOf(editor.deck, 0)).toEqual(linksOf(before, 0));
});
