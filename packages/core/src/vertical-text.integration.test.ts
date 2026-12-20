import {
  autoFitTextBox,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  fitTextBox,
  getTextBody,
  insertText,
  type ShapeElement,
  TEXT_VERTICAL_MODES,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

function setup(vertical: (typeof TEXT_VERTICAL_MODES)[number]) {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(1000, 2000, 300000, 400000),
        createTextBody([createParagraph([createTextRun("本文")])], { vertical, autofit: { kind: "resizeShape" } }),
      ),
    ]),
  );
  return new Editor(deck);
}
it.each(TEXT_VERTICAL_MODES.filter((v) => v !== "horz"))("縦書き%sは高さで計測し、折り返すと幅を広げて開始辺を保つ", (vertical) => {
  const editor = setup(vertical),
    before = editor.deck;
  const ops = autoFitTextBox(before, "t", (_body, inline) => {
    expect(inline).toBe(400000);
    return { width: 500000, height: 300000 };
  });
  expect(editor.transact({ operations: ops }).ok).toBe(true);
  const frame = editor.deck.slides[0]!.elements[0]!.frame;
  expect(frame).toMatchObject({ cx: 500000, cy: 400000, y: 2000 });
  expect(frame.x).toBe(["eaVert", "vert", "wordArtVertRtl"].includes(vertical) ? -199000 : 1000);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});

it("手動の内容合わせと縮小も縦書きの物理的な幅・高さを使う", () => {
  const editor = setup("eaVert");
  expect(editor.transact({ operations: fitTextBox(editor.deck, "t", "height", () => ({ width: 500000, height: 300000 })) }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]!.frame).toMatchObject({ cx: 500000, cy: 400000 });
  expect(editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { vertical: null } }] }).ok).toBe(true);
  expect(getTextBody(editor.deck, "t").vertical).toBeUndefined();
  expect(editor.undo()?.ok).toBe(true);
  expect(getTextBody(editor.deck, "t").vertical).toBe("eaVert");
});

it("文字方向と本文変更のランダム列を完全にUndo/Redoできる", () => {
  const editor = setup("horz"),
    before = editor.deck;
  let seed = 17;
  for (let i = 0; i < 30; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const operations =
      i % 2
        ? insertText(editor.deck, { elementId: "t" }, 0, "追記")
        : [
            {
              type: "setTextBodyProps" as const,
              elementId: "t",
              props: { vertical: TEXT_VERTICAL_MODES[seed % TEXT_VERTICAL_MODES.length]! },
            },
          ];
    expect(editor.transact({ operations }).ok).toBe(true);
  }
  const after = editor.deck;
  while (editor.canUndo) expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  while (editor.canRedo) expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
  expect((after.slides[0]!.elements[0] as ShapeElement).text!.vertical).toBeDefined();
});
