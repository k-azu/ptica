import { textLength } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { renderSlide } from "@ptica/renderer";
import { domFromTextPosition, isAvoidedPosition, textPositionFromDom } from "@ptica/renderer/engine";
import { Window } from "happy-dom";
import { describe, expect, it } from "vitest";

const doc = new Window().document as unknown as Document;

function textRoot() {
  const deck = createEmptyDeck();
  const style = { bold: true };
  const body = createTextBody([
    createParagraph([createTextRun("ab", style), createTextRun("文章です。続き")], { bullet: { kind: "char", char: "•", size: 100000 } }),
    createParagraph([createTextRun("x"), { type: "break", style: createParagraph([createTextRun("x")]).endStyle }, createTextRun("y")]),
    createParagraph([]),
    createParagraph([createTextRun("z")]),
  ]);
  const el = createTextBox("t", createFrame(0, 0, 1000, 500), body);
  deck.slides.push(createSlide("s", [el]));
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  // Range の比較は、文書の中にある DOM で行う（編集中の DOM は常に文書の中にある）。
  doc.body.replaceChildren(root);
  return { text: root.querySelector(".cx-text")!, length: textLength((el as ShapeElement).text!) };
}

describe("text positions in the rendered DOM", () => {
  it("round-trips every position, skipping bullets, hanging spacers and paragraph-end markers", () => {
    const { text, length } = textRoot();
    expect(length).toBe(9 + 1 + 3 + 1 + 0 + 1 + 1);
    for (let pos = 0; pos <= length; pos++) {
      const { node, offset } = domFromTextPosition(text, pos);
      expect(textPositionFromDom(text, node, offset), `pos ${pos}`).toBe(pos);
    }
  });

  it("maps container positions and points inside skipped elements", () => {
    const { text } = textRoot();
    const ps = text.querySelectorAll(".cx-p");
    expect(textPositionFromDom(text, text, 1)).toBe(10); // 2段落目の先頭
    expect(textPositionFromDom(text, ps[0]!.querySelector(".cx-bullet")!.firstChild!, 1)).toBe(0);
    expect(textPositionFromDom(text, ps[2]!.querySelector("[data-end]")!, 0)).toBe(14);
    expect(domFromTextPosition(text, 14).node.parentElement?.closest("[data-end]")).not.toBeNull();
  });
});

describe("positions around hanging punctuation", () => {
  it("never places the caret inside a hanging mark or spacer", () => {
    const deck = createEmptyDeck();
    const el = createTextBox("t", createFrame(0, 0, 1000, 500), createTextBody([createParagraph([createTextRun("です。続き。")])]));
    deck.slides.push(createSlide("s", [el]));
    const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
    doc.body.replaceChildren(root);
    const text = root.querySelector(".cx-text")!;
    expect(text.querySelectorAll("[data-hang-mark]")).toHaveLength(2);
    for (let pos = 0; pos <= 6; pos++) {
      const { node, offset } = domFromTextPosition(text, pos);
      expect(isAvoidedPosition(node), `pos ${pos}`).toBe(false);
      expect(textPositionFromDom(text, node, offset), `pos ${pos}`).toBe(pos);
    }
    // 句読点の直後は、次の文字の前（空白の後ろ）に置く。
    expect(domFromTextPosition(text, 3).node.textContent).toBe("続き");
  });
});

it("タブは1文字として数え、入力・IMEのカーソルは固定幅の中に置かない", () => {
  const deck = createEmptyDeck();
  const body = createTextBody([createParagraph([createTextRun("\tA\t\tB\t")])]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 2000000), body)]));
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  doc.body.replaceChildren(root);
  const text = root.querySelector(".cx-text")!;
  expect(text.querySelectorAll("[data-tab]")).toHaveLength(4);
  for (let pos = 0; pos <= textLength(body); pos++) {
    const point = domFromTextPosition(text, pos);
    expect(isAvoidedPosition(point.node), String(pos)).toBe(false);
    expect(textPositionFromDom(text, point.node, point.offset), String(pos)).toBe(pos);
  }
});

it("段落末マーカーが空でも、末尾空白の各位置と次段落へのカーソルを保つ", () => {
  const deck = createEmptyDeck();
  const body = createTextBody([
    createParagraph([createTextRun("末尾 "), createTextRun("　 "), createTextRun("")]),
    createParagraph([]),
    createParagraph([createTextRun("次")]),
  ]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 2000000), body)]));
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  doc.body.replaceChildren(root);
  const text = root.querySelector(".cx-text")!;
  expect(text.querySelector("[data-end]")!.textContent).toBe("");
  for (let pos = 0; pos <= textLength(body); pos++) {
    const point = domFromTextPosition(text, pos);
    expect(textPositionFromDom(text, point.node, point.offset), String(pos)).toBe(pos);
  }
});

it.each(["", "本文\n", "Body."])("箇条書きの段落末 %j に入力できる文字ノードへカーソルを戻す", (value) => {
  const deck = createEmptyDeck();
  const style = createTextRun("").style;
  const inlines = value.endsWith("\n")
    ? [createTextRun(value.slice(0, -1)), { type: "break" as const, style }]
    : value
      ? [createTextRun(value)]
      : [];
  const body = createTextBody([createParagraph(inlines, { bullet: { kind: "char", char: "•", size: 100000 } })]);
  deck.slides.push(createSlide("s", [createTextBox("t", createFrame(0, 0, 3000000, 2000000), body)]));
  const root = renderSlide(deck, deck.slides[0]!, { document: doc }).element;
  doc.body.replaceChildren(root);
  const text = root.querySelector(".cx-text")!;
  const point = domFromTextPosition(text, textLength(body));
  expect(point.node.nodeType).toBe(3);
  expect(point.node.parentElement?.closest("[data-end]")).not.toBeNull();
  expect(textPositionFromDom(text, point.node, point.offset)).toBe(textLength(body));
});
