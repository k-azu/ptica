import { expect, it } from "vitest";
import { createEmptyDeck, createFreeform, createSlide, Editor, moveBy, moveCustomGeometryVertex } from "./model.ts";

it("新規作成・移動・制御点変更を混ぜ、UndoとRedoで全て復元する", () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck),
    before = editor.deck;
  let seed = 17;
  for (let i = 0; i < 24; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const id = `curve${i}`;
    const shape = createFreeform(
      id,
      [
        { x: seed % 1000, y: 100 },
        { x: 2000, y: 3000, outgoing: { x: 3000, y: 4000 } },
        { x: 4000, y: 1000 },
      ],
      i % 2 === 0,
    );
    expect(editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: i, element: shape }] }).ok).toBe(
      true,
    );
    expect(editor.transact({ operations: moveBy(editor.deck, [id], 100, 200) }).ok).toBe(true);
    const current = editor.deck.slides[0]!.elements.at(-1)!;
    if (current.type !== "shape") throw new Error("図形がありません");
    expect(editor.transact({ operations: moveCustomGeometryVertex(current, 1, { x: 1000, y: 2000 }) }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
