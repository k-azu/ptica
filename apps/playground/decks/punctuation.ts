// 句読点のぶら下げと、その前後のカーソル・IME の入力を確かめるデッキ。
// usage: pnpm playground apps/playground/decks/punctuation.ts
//
// テキストボックスの幅は、18pt の全角でちょうど10文字が入る幅（余白 0）。11文字目の句読点が行末からはみ出してぶら下がる。
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  inches,
  points,
} from "@ptica/extension-office/model";

export const deck = createEmptyDeck();
const font = { latin: { kind: "name", value: "Yu Gothic" }, eastAsian: { kind: "name", value: "Yu Gothic" } } as const;
// 全角10文字の幅に、丸めの誤差の分だけ足す。
const width = 10 * points(18) + points(2);

function box(id: string, y: number, label: string, lines: string[]) {
  const paragraphs = lines.map((t) => createParagraph([createTextRun(t, { size: 1800, fonts: font })]));
  return [
    createTextBox(
      `${id}-label`,
      createFrame(inches(0.5), inches(y), inches(6), inches(0.3)),
      createTextBody([createParagraph([createTextRun(label, { size: 1100, color: { kind: "rgb", value: "7F7F7F" } })])]),
    ),
    createTextBox(
      id,
      createFrame(inches(0.5), inches(y + 0.3), width, inches(1.2)),
      createTextBody(paragraphs, { insets: { left: 0, top: 0, right: 0, bottom: 0 } }),
      { line: { kind: "solid", color: { kind: "rgb", value: "BFBFBF" }, width: 6350, dash: "solid", headEnd: none(), tailEnd: none() } },
    ),
  ];
}

function none() {
  return { type: "none", width: "med", length: "med" } as const;
}

deck.slides.push(
  createSlide("punctuation", [
    ...box("mid-period", 0.4, "段落の途中で、行末の「。」がぶら下がる", ["あいうえおかきくけこ。さしすせそ"]),
    ...box("mid-comma", 2.2, "段落の途中で、行末の「、」がぶら下がる", ["あいうえおかきくけこ、さしすせそ"]),
    ...box("end-period", 4.0, "段落の末尾の「。」がぶら下がる（2段落目は比較用）", ["あいうえおかきくけこ。", "さしすせそ。"]),
  ]),
);
