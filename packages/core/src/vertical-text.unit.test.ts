import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  getTextBody,
  inspectSlide,
  minimumTextHeight,
  type TEXT_VERTICAL_MODES,
} from "@ptica/core/engine";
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
  return deck;
}
it("縦書きのはみ出し検査は高さを渡し、固定幅に収まる最小高さを求める", () => {
  const deck = setup("eaVert");
  const result = inspectSlide(deck, "s", (_body, inline) => {
    expect(inline).toBe(400000);
    return { width: 200000, height: 300000 };
  });
  expect(result.issues).toEqual([]);
  const body = getTextBody(deck, "t");
  expect(
    minimumTextHeight(body, 50000, (text, inline) =>
      text.wrap ? { width: Math.ceil(1000000 / Math.max(1, inline)) * 10000, height: inline } : { width: 10000, height: 1000000 },
    ),
  ).toBe(200000);
});
