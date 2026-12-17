import { expect, it } from "vitest";
import {
  addStandardMaster,
  applyMasterLayout,
  createEmptyDeck,
  createFrame,
  createShape,
  createSlide,
  Editor,
  type Operation,
  resetSlideLayouts,
} from "./model.ts";

it("resets the layouts of several slides in a document with Office drawings", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s1"), createSlide("s2"));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: addStandardMaster(editor.deck, "m1") }).ok).toBe(true);
  const layoutId = editor.deck.masterLayouts![0]!.id;
  const apply = [...applyMasterLayout(editor.deck, "s1", layoutId), ...applyMasterLayout(editor.deck, "s2", layoutId)];
  expect(editor.transact({ operations: apply }).ok).toBe(true);
  const placeholders = editor.deck.slides.map((slide) => slide.elements.filter((el) => el.placeholder).map((el) => el.id));
  expect(placeholders.every((ids) => ids.length > 0)).toBe(true);
  // A five-point star is an Office drawing, which the core model of a bare editor rejects.
  const star = { ...createShape("star", "rect", createFrame(0, 0, 1000, 1000)), geometry: "star5" } as never;
  const edits: Operation[] = [
    { type: "insertElement", slideId: "s2", parentId: null, index: 0, element: star },
    ...placeholders.flat().map((elementId): Operation => ({ type: "deleteElement", elementId })),
  ];
  expect(editor.transact({ operations: edits }).ok).toBe(true);

  const operations = resetSlideLayouts(editor.deck, ["s1", "s2"]);

  expect(editor.transact({ operations }).ok).toBe(true);
  expect(editor.deck.slides.map((slide) => slide.elements.filter((el) => el.placeholder).length)).toEqual(
    placeholders.map((ids) => ids.length),
  );
  expect(editor.deck.slides[1]!.elements.some((el) => el.id === "star")).toBe(true);
});
