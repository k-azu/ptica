// @vitest-environment happy-dom
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  getTextBody,
  points,
  type TextStylePatch,
} from "@ptica/core/engine";
import { afterEach, expect, it } from "vitest";
import { SlideCanvas } from "./slide-canvas.ts";

const views: SlideCanvas[] = [];
afterEach(() => {
  for (const canvas of views.splice(0)) canvas.dispose();
  document.body.replaceChildren();
});
function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [
      createTextBox(
        "t",
        createFrame(0, 0, points(600), points(400)),
        createTextBody(
          Array.from({ length: 9 }, (_, level) =>
            createParagraph([createTextRun("abc")], {
              level,
              bullet: { kind: "number", scheme: "arabicPeriod", startAt: 12345 },
              marginLeft: points(24 + level * 18),
              indent: -points(6),
            }),
          ),
        ),
      ),
    ]),
  );
  const root = document.createElement("div");
  document.body.append(root);
  const canvas = new SlideCanvas(root, { editor: new Editor(deck) });
  views.push(canvas);
  canvas.select(["t"]);
  return canvas;
}
const positions = (canvas: SlideCanvas) => getTextBody(canvas.editor.deck, "t").paragraphs.map((p) => [p.marginLeft, p.indent]);

it.each<TextStylePatch>([
  { size: 3600 },
  { bold: true },
  { fonts: { latin: { kind: "name", value: "Arial" } } },
  { color: { kind: "rgb", value: "FF0000" } },
])("書式変更 %j は全階層の記号位置と本文位置を保持し、一度でUndo/Redoできる", (style) => {
  const canvas = setup();
  const before = canvas.editor.deck;
  const expected = positions(canvas);
  canvas.formatSelection(style);
  const after = canvas.editor.deck;
  expect(after).not.toBe(before);
  expect(positions(canvas)).toEqual(expected);
  canvas.undo();
  expect(canvas.editor.deck).toEqual(before);
  canvas.redo();
  expect(canvas.editor.deck).toEqual(after);
});
it("種類の切り替えだけにPowerPointの最小幅を確保し、記号変更や長い番号では広げない", () => {
  const canvas = setup();
  const original = positions(canvas);
  canvas.formatSelection({}, { bullet: { kind: "char", char: "•", size: 200000 } });
  // PowerPointの標準ボタンで、本文24pt・ぶら下げ6ptの番号から記号へ切り替えた実測値。
  const symbols = original.map(([left]) => [left! + points(16.5), -points(22.5)]);
  expect(positions(canvas)).toEqual(symbols);
  for (const char of ["●", "○", "■", "◆", "✓", "→"]) {
    canvas.formatSelection({}, { bullet: { kind: "char", char, size: 200000 } });
    expect(positions(canvas)).toEqual(symbols);
  }
  canvas.formatSelection({}, { bullet: { kind: "number", scheme: "arabicPeriod", startAt: 1 } });
  const numbers = original.map(([left]) => [left! + points(21), -points(27)]);
  expect(positions(canvas)).toEqual(numbers);
  canvas.formatSelection({}, { bullet: { kind: "number", scheme: "romanUcPeriod", startAt: 3888 } });
  expect(positions(canvas)).toEqual(numbers);
});
it("読み込み・選択・明示的な位置指定では記号幅による補正を加えない", () => {
  const canvas = setup();
  const before = canvas.editor.deck;
  canvas.select([]);
  canvas.select(["t"]);
  expect(canvas.editor.deck).toBe(before);
  canvas.formatSelection({}, { marginLeft: points(30), indent: -points(3) });
  expect(positions(canvas)).toEqual(Array.from({ length: 9 }, () => [points(30), -points(3)]));
  const valid = canvas.editor.deck;
  canvas.formatSelection({ size: 0 });
  expect(canvas.editor.deck).toBe(valid);
});
