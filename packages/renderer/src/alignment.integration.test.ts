// 句読点のぶら下げと横揃えの計測を、段落の数によらず1回の計測領域にまとめることを確かめる。
// 計測の結果そのもの（座標）は実ブラウザの alignment-check で確かめる。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
} from "@ptica/extension-office/model";
import { createSlideView } from "@ptica/renderer";
import { Window } from "happy-dom";
import { expect, it } from "vitest";
import { refreshTextLayout } from "./alignment.ts";
import { createUnits } from "./style.ts";
import { renderTextBody } from "./text.ts";

/** body へ直接加えた要素の数を数える。計測領域は body の直下に置かれる。 */
function countBodyInsertions(doc: Document): { count: () => number } {
  let count = 0;
  const append = doc.body.append.bind(doc.body);
  doc.body.append = (...nodes: (Node | string)[]) => {
    count += nodes.length;
    append(...nodes);
  };
  return { count: () => count };
}

const paragraph = (align: "center" | "right" | "justify") => createParagraph([createTextRun("句読点、を含む。文章")], { align });

it.each([true, false])("DiagramML本文=%sの行間余白を使い分け、再計測でも重複させない", (diagramText) => {
  const doc = new Window().document as unknown as Document;
  const body = createTextBody([
    createParagraph([createTextRun("本文")]),
    createParagraph([createTextRun("固定")], { lineSpacing: { kind: "points", value: 2400 } }),
  ]);
  const box = renderTextBody(
    body,
    {
      doc,
      units: createUnits(1 / 9525),
      theme: createEmptyDeck().theme,
      fontMetrics: () => ({ ascent: 0.985, descent: 0.302, lineGap: 0.5 }),
      diagramText,
    },
    400,
  );
  const paragraphs = box.querySelectorAll<HTMLElement>(".cx-p");
  expect(Number(paragraphs[0]!.style.lineHeight)).toBeCloseTo(diagramText ? 1.7 : 1.2);
  expect(paragraphs[1]!.style.lineHeight).toBe("32px");
  refreshTextLayout(box);
  expect(Number(paragraphs[0]!.style.lineHeight)).toBeCloseTo(diagramText ? 1.7 : 1.2);
  refreshTextLayout(box, { fontsChanged: true, fontMetrics: () => ({ ascent: 1, descent: 0.2, lineGap: 0 }) });
  expect(Number(paragraphs[0]!.style.lineHeight)).toBeCloseTo(1.2);
});

it.each(["horz", "eaVert", "vert270"] as const)("%sの本文の複数段落を1つの計測領域でまとめて測る", (vertical) => {
  const doc = new Window().document as unknown as Document;
  const counter = countBodyInsertions(doc);
  const deck = createEmptyDeck();
  const body = createTextBody([paragraph("center"), paragraph("right"), paragraph("justify"), paragraph("center")], { vertical });
  const box = renderTextBody(body, { doc, units: createUnits(1 / 9525), theme: deck.theme }, 400);
  expect(box.querySelectorAll(".cx-p")).toHaveLength(4);
  expect(counter.count()).toBe(1);
});

it("スライドの描画では、描き直した全要素の段落を1つの計測領域でまとめて測る", () => {
  const doc = new Window().document as unknown as Document;
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide(
      "s",
      Array.from({ length: 10 }, (_, i) =>
        createTextBox(`t${i}`, createFrame(0, i * 100000, 3000000, 500000), createTextBody([paragraph("center"), paragraph("right")])),
      ),
    ),
  );
  const editor = new Editor(deck);
  const view = createSlideView({ document: doc });
  doc.body.append(view.element);
  const counter = countBodyInsertions(doc);
  view.update(editor.deck, editor.deck.slides[0]!);
  expect(view.element.querySelectorAll(".cx-p")).toHaveLength(20);
  expect(counter.count()).toBe(1);
  // 句読点のない段落・左揃えだけのスライドでは計測領域を作らない。
  const plain = createEmptyDeck();
  plain.slides.push(
    createSlide("p", [createTextBox("p1", createFrame(0, 0, 3000000, 500000), createTextBody([createParagraph([createTextRun("本文")])]))]),
  );
  const plainDeck = new Editor(plain).deck;
  view.update(plainDeck, plainDeck.slides[0]!);
  expect(counter.count()).toBe(1);
});

it("再計測も描画済みの全段落を1つの計測領域でまとめて測る", () => {
  const doc = new Window().document as unknown as Document;
  const deck = createEmptyDeck();
  const body = createTextBody([paragraph("center"), paragraph("right"), paragraph("center")]);
  const box = renderTextBody(body, { doc, units: createUnits(1 / 9525), theme: deck.theme }, 400);
  doc.body.append(box);
  const counter = countBodyInsertions(doc);
  refreshTextLayout(box);
  expect(counter.count()).toBe(1);
});
