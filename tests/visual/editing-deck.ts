import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  points,
  setPlainText,
} from "../../packages/extension-office/src/model.ts";

export const requiredFonts = ["Meiryo", "Calibri"];
export const deck = createEmptyDeck();
deck.theme.fonts.major = deck.theme.fonts.minor = { latin: "Calibri", eastAsian: "Meiryo" };
const frame = (x: number, y: number, w: number, h: number) => createFrame(points(x), points(y), points(w), points(h));
const text = (value: string, size: number) => createTextBody([createParagraph([createTextRun(value, { size: size * 100 })])]);
const body = "資料の作成を進めます。Q2のレビューは6月に実施します。";
const cell = "確認は6月です。";
const table = createTable("table", frame(36, 196, 368, 60), 2, 2);
table.name = "table";
for (const [i, value] of ["項目", "予定", "レビュー", cell].entries()) table.cells[i]!.text = text(value, 14);
deck.slides.push(
  createSlide("s", [
    createTextBox("heading", frame(36, 24, 540, 54), text("進捗レポート", 24), { name: "heading" }),
    createTextBox("body", frame(36, 90, 278, 96), text(body, 16), { name: "body" }),
    table,
  ]),
);
export const edits = [
  ...setPlainText(deck, { elementId: "body" }, `${body}完了後に結果を共有します。`),
  ...setPlainText(deck, { elementId: "table", cellId: "table.r1c1" }, `${cell}担当者が内容を確認します。`),
];
