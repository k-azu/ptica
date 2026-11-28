// 比較器のブラウザ検証用。PowerPoint 参照を作る際にも同じデッキを使う。
import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createImage,
  createLine,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  degrees,
  inches,
} from "../../packages/extension-office/src/model.ts";
import { images, deck as sample } from "../../packages/ooxml/examples/sample-deck.ts";

export { images };
export const deck = createEmptyDeck();
deck.theme.fonts = { major: { latin: "Arial", eastAsian: "sans-serif" }, minor: { latin: "Arial", eastAsian: "sans-serif" } };
deck.assets = sample.assets;
export const caseIds = ["mixed", "blank-middle", "breaks"];
const frame = (x: number, y: number, w: number, h: number) => createFrame(inches(x), inches(y), inches(w), inches(h));
const run = (s: string, size = 1800) => createTextRun(s, { size });

deck.slides.push(
  createSlide("text-regressions", [
    createTextBox(
      "mixed",
      frame(0.5, 0.5, 5, 2),
      createTextBody([
        createParagraph([run("Small ", 1200), run("Large ", 2800), run("normal")]),
        createParagraph([run("Second paragraph")]),
      ]),
    ),
    createTextBox(
      "blank-middle",
      frame(7, 0.5, 5, 3),
      createTextBody([createParagraph([run("Before blank")]), createParagraph([]), createParagraph([run("After blank")])]),
    ),
    createTextBox(
      "breaks",
      frame(0.5, 4, 8, 2),
      createTextBody([createParagraph([run("Before break"), { type: "break", style: run("x").style }, run("After break")])]),
    ),
  ]),
);

deck.slides.push(
  createSlide("graphics-regressions", [
    createShape("rounded", "roundRect", { ...frame(0.5, 0.5, 3, 2), rot: degrees(20), flipH: true }),
    createShape("oval", "ellipse", frame(4.5, 0.5, 3, 2)),
    createLine("arrow", { x: inches(1), y: inches(4) }, { x: inches(6), y: inches(5) }, { arrow: true }),
    createGroup("nested", [createGroup("inner", [createShape("child", "rect", frame(8, 4, 2, 1))], { rot: degrees(20) })], { flipV: true }),
    createImage(
      "crop",
      deck.assets[0]!.id,
      { ...frame(9, 0.5, 2, 2), rot: degrees(15), flipH: true },
      { crop: { left: 25000, top: 10000, right: 0, bottom: 20000 } },
    ),
  ]),
);
