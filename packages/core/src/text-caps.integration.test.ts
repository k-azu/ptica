import {
  applyFormat,
  copyFormat,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
  setTextStyle,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

it("大文字指定が異なる隣接ランを混ぜず、書式変更とUndoで元の文字列・書式を保つ", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, 2000000, 1000000),
        createTextBody([createParagraph([createTextRun("a", { caps: "all" }), createTextRun("b", { caps: "none" })])]),
      ),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  expect(getTextBody(before, "t").paragraphs[0]!.inlines).toHaveLength(2);
  expect(editor.transact({ operations: setTextStyle(editor.deck, { elementId: "t", from: 0, to: 2 }, { caps: "all" }) }).ok).toBe(true);
  expect(getTextBody(editor.deck, "t").paragraphs[0]!.inlines).toEqual([
    expect.objectContaining({ text: "ab", style: expect.objectContaining({ caps: "all" }) }),
  ]);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});
it("指定なしの書式をコピーするとコピー先の大文字指定を解除する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("plain", createFrame(0, 0, 2000000, 1000000), createTextBody([createParagraph([createTextRun("Normal")])])),
      createTextBox(
        "caps",
        createFrame(3000000, 0, 2000000, 1000000),
        createTextBody([createParagraph([createTextRun("original", { caps: "all" })])]),
      ),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  expect(
    editor.transact({ operations: applyFormat(editor.deck, { elementId: "caps" }, copyFormat(editor.deck, { elementId: "plain" })) }).ok,
  ).toBe(true);
  expect(getTextBody(editor.deck, "caps").paragraphs[0]!.inlines[0]).toMatchObject({ text: "original", style: { caps: "none" } });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});
it("範囲ごとの大文字指定をランダムに変えても全Undo/Redoで一致する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox("t", createFrame(0, 0, 2000000, 1000000), createTextBody([createParagraph([createTextRun("AbcDefgH")])])),
    ]),
  );
  const editor = new Editor(deck),
    before = editor.deck;
  let seed = 23;
  for (let i = 0; i < 30; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const from = seed % 8,
      to = from + 1 + ((seed >>> 8) % (8 - from));
    const caps = (["none", "all", "small"] as const)[(seed >>> 16) % 3]!;
    expect(editor.transact({ operations: setTextStyle(editor.deck, { elementId: "t", from, to }, { caps }) }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
