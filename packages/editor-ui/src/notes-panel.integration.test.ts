// @vitest-environment happy-dom
import { createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import { afterEach, beforeEach, expect, it } from "vitest";
import { StandardEditor } from "./standard-editor.ts";

let ui: StandardEditor;
beforeEach(() => {
  const deck = createEmptyDeck();
  deck.slides = [
    { ...createSlide("a", []), notes: "Greet the board" },
    { ...createSlide("b", []), notes: "Sales grew, and sales cost less" },
  ];
  ui = new StandardEditor(document.body, { deck });
});
afterEach(() => {
  ui.dispose();
  document.body.replaceChildren();
});
const title = () => document.querySelector(".pg-notes-title")!.textContent;
const field = () => document.querySelector<HTMLTextAreaElement>('[aria-label="発表者ノート本文"]')!;
const selected = () => field().value.slice(field().selectionStart, field().selectionEnd);
const marked = () => document.querySelector(".pg-notes-found mark")?.textContent;
const place = () => [...document.querySelectorAll(".pg-scope")].map((node) => node.textContent);
const tab = () => document.querySelector('[role="tab"][aria-selected="true"]')!.textContent;

it("says which slide the notes and the panel are for, also after the slide moved", () => {
  expect([title(), field().value]).toEqual(["スライド1 のノート", "Greet the board"]);
  ui.canvas.selectSlide(1);
  expect([title(), field().value]).toEqual(["スライド2 のノート", "Sales grew, and sales cost less"]);
  const { canvas } = ui;
  canvas.execute([{ type: "moveSlide", slideId: "b", index: 0 }]);
  expect(canvas.state.slideId).toBe("b");
  expect([title(), field().value]).toEqual(["スライド1 のノート", "Sales grew, and sales cost less"]);
  expect(place()).toEqual(["文書", "スライド1"]);
});

it("opens the notes that a search found, selects the words there, and marks them while the search box has the focus", () => {
  const { find } = ui.canvas;
  find.open();
  find.search("sales", {});
  expect([tab(), title(), field().selectionStart, selected(), marked()]).toEqual(["ノート", "スライド2 のノート", 0, "Sales", "Sales"]);
  find.next();
  expect([field().selectionStart, selected(), marked()]).toEqual([16, "sales", "sales"]);
  // The words may have moved with a change of others.
  ui.canvas.editor.transact({ operations: [{ type: "setSlideProps", slideId: "b", props: { notes: "No sales" } }], origin: "external" });
  expect(marked()).toBeUndefined();
  find.next();
  expect(marked()).toBe("sales");
  find.close();
  expect(marked()).toBeUndefined();
});

it("takes the mark away once the person writes in the notes, or the search finds nothing", () => {
  const { find } = ui.canvas;
  find.open();
  find.search("board", {});
  expect(marked()).toBe("board");
  find.search("boards", {});
  expect(marked()).toBeUndefined();
  find.search("board", {});
  field().value = "Greet the board first";
  field().dispatchEvent(new InputEvent("input", { bubbles: true }));
  expect(marked()).toBeUndefined();
  expect(ui.canvas.editor.deck.slides[0]!.notes).toBe("Greet the board first");
});
