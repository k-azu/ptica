// 結合・解除・行列編集・書式をWindows版PowerPointで確認するための共通フィクスチャ。
import {
  changeTableAxis,
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  Editor,
  mergeTableCells,
  setPlainText,
  setTableCellProps,
  splitTableCell,
  type TableElement,
} from "@ptica/extension-office/model";

export function tableDeck() {
  const deck = createEmptyDeck();
  for (const [index, merge] of [
    { row: 0, column: 0, rowSpan: 1, columnSpan: 3 },
    { row: 0, column: 0, rowSpan: 3, columnSpan: 1 },
    { row: 0, column: 0, rowSpan: 2, columnSpan: 2 },
    null,
  ].entries()) {
    const table = createTable(`table${index}`, createFrame(914400, 914400, 10058400, 4572000), 4, 4);
    deck.slides.push(createSlide(`slide${index}`, [table]));
    for (const cell of table.cells) cell.text.insets = { left: 91440, right: 91440, top: 45720, bottom: 45720 };
    const editor = new Editor(deck);
    const apply = (operations: Parameters<Editor["transact"]>[0]["operations"]) => {
      const result = editor.transact({ operations });
      if (!result.ok) throw new Error(JSON.stringify(result.errors));
    };
    for (const cell of table.cells)
      apply(setPlainText(editor.deck, { elementId: table.id, cellId: cell.id }, `${cell.row + 1}行${cell.column + 1}列`));
    apply(
      setTableCellProps(editor.deck, table.id, table.cells[0]!.id, {
        fill: { kind: "solid", color: { kind: "rgb", value: "D9EAF7" } },
        text: {
          ...table.cells[0]!.text,
          anchor: "middle",
          paragraphs: [
            {
              ...table.cells[0]!.text.paragraphs[0]!,
              align: "center",
              inlines: [
                {
                  type: "text",
                  text: "結合セル 日本語 / Merged",
                  style: { ...table.cells[0]!.text.paragraphs[0]!.endStyle, bold: true, size: 2000 },
                },
              ],
            },
          ],
        },
      }),
    );
    if (merge) apply(mergeTableCells(editor.deck, table.id, merge));
    else {
      apply(mergeTableCells(editor.deck, table.id, { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }));
      apply(changeTableAxis(editor.deck, table.id, "row", 1, "insert"));
      apply(changeTableAxis(editor.deck, table.id, "column", 0, "delete"));
      apply(splitTableCell(editor.deck, table.id, table.cells[0]!.id));
      // 解除後の小さいセルにも収まる比較用の本文を入れる。結合時の全文字保持はCoreのテストで検査する。
      const current = editor.deck.slides[index]!.elements[0] as TableElement;
      for (const cell of current.cells)
        apply(setPlainText(editor.deck, { elementId: table.id, cellId: cell.id }, `${cell.row + 1}行${cell.column + 1}列`));
    }
    deck.slides[index] = structuredClone(editor.deck.slides[index]!);
  }
  return deck;
}
export const deck = tableDeck();
export const images = {};
