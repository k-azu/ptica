import { applyOperation, locateElement, OperationError } from "./apply.ts";
import { setPlainText } from "./commands.ts";
import type { Operation } from "./drawing-operations.ts";
import type { Deck, TableElement } from "./drawing-view.ts";
import { changeTableAxis, type TableRange, tableCellAt } from "./table.ts";

function target(deck: Deck, id: string): TableElement {
  const table = locateElement(deck, id)?.element;
  if (table?.type !== "table") throw new OperationError("invalid-target", "Table not found.");
  return table;
}

/** 選択は結合セル全体を含む長方形に限る。 */
function cellsIn(table: TableElement, range: TableRange) {
  const { row, column, rowSpan, columnSpan } = range;
  if (
    ![row, column, rowSpan, columnSpan].every(Number.isInteger) ||
    row < 0 ||
    column < 0 ||
    rowSpan < 1 ||
    columnSpan < 1 ||
    row + rowSpan > table.rows.map((r) => r.height).length ||
    column + columnSpan > table.columns.map((c) => c.width).length
  )
    throw new OperationError("invalid-range", "Cell range outside the table.");
  const cells = table.cells.filter(
    (c) => c.row < row + rowSpan && c.row + c.rowSpan > row && c.column < column + columnSpan && c.column + c.columnSpan > column,
  );
  if (
    cells.some(
      (c) => c.row < row || c.column < column || c.row + c.rowSpan > row + rowSpan || c.column + c.columnSpan > column + columnSpan,
    )
  )
    throw new OperationError("invalid-range", "Select the entire merged cell.");
  return cells;
}

export function clearTableCells(deck: Deck, id: string, range: TableRange): Operation[] {
  return cellsIn(target(deck, id), range).flatMap((cell) => setPlainText(deck, id, "", cell.id));
}

/** TSVの引用符で、セル内の改行・タブ・引用符を保持する。結合セルの本文は左上だけに出力する。 */
export function tableToTsv(table: TableElement, range: TableRange): string {
  cellsIn(table, range);
  const quote = (s: string) => (/[\t\r\n"]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s);
  return Array.from({ length: range.rowSpan }, (_, r) =>
    Array.from({ length: range.columnSpan }, (_, c) => {
      const row = range.row + r,
        column = range.column + c;
      const cell = tableCellAt(table, row, column)!;
      return cell.row === row && cell.column === column
        ? quote(cell.text.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join("")).join("\n"))
        : "";
    }).join("\t"),
  ).join("\r\n");
}

export function parseTableTsv(text: string): string[][] {
  const rows: string[][] = [[]];
  let value = "",
    quoted = false,
    closed = false;
  const field = () => {
    rows.at(-1)!.push(value);
    value = "";
    closed = false;
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          value += '"';
          i++;
        } else {
          quoted = false;
          closed = true;
        }
      } else value += ch;
    } else if (ch === "\t") field();
    else if (ch === "\n" || ch === "\r") {
      field();
      rows.push([]);
      if (ch === "\r" && text[i + 1] === "\n") i++;
    } else if (ch === '"' && value === "" && !closed) quoted = true;
    else {
      if (closed) throw new OperationError("invalid-tsv", "Only delimiters may follow a closing quote.");
      value += ch;
    }
  }
  if (quoted) throw new OperationError("invalid-tsv", "Unclosed quote in cell.");
  field();
  if (rows.length > 1 && rows.at(-1)!.length === 1 && rows.at(-1)![0] === "" && /[\r\n]$/.test(text)) rows.pop();
  const columns = Math.max(...rows.map((r) => r.length));
  if (rows.length > 100 || columns > 100) throw new OperationError("invalid-range", "Paste at most 100 rows and 100 columns.");
  return rows.map((r) => [...r, ...Array<string>(columns - r.length).fill("")]);
}

/** 足りない行列は追加する。結合先の複数の値を黙って捨てず、曖昧な貼り付けは全体を拒否する。 */
export function pasteTableTsv(deck: Deck, id: string, row: number, column: number, text: string): Operation[] {
  const values = parseTableTsv(text);
  if (![row, column].every(Number.isInteger) || row < 0 || column < 0 || row + values.length > 100 || column + values[0]!.length > 100)
    throw new OperationError("invalid-range", "The paste exceeds table limits.");
  let next = deck;
  const operations: Operation[] = [];
  for (const [axis, length] of [
    ["row", row + values.length],
    ["column", column + values[0]!.length],
  ] as const) {
    let table = target(next, id);
    while ((axis === "row" ? table.rows.map((r) => r.height).length : table.columns.map((c) => c.width).length) < length) {
      const ops = changeTableAxis(
        next,
        id,
        axis,
        axis === "row" ? table.rows.map((r) => r.height).length : table.columns.map((c) => c.width).length,
        "insert",
      );
      for (const op of ops) next = applyOperation(next, op).deck;
      operations.push(...ops);
      table = target(next, id);
    }
  }
  const table = target(next, id);
  if (values.length === 1 && values[0]!.length === 1)
    return [...operations, ...setPlainText(next, id, values[0]![0]!, tableCellAt(table, row, column)!.id)];
  for (const cell of cellsIn(table, { row, column, rowSpan: values.length, columnSpan: values[0]!.length })) {
    for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
      for (let c = cell.column; c < cell.column + cell.columnSpan; c++)
        if ((r !== cell.row || c !== cell.column) && values[r - row]![c - column] !== "")
          throw new OperationError("invalid-range", "Multiple values target one merged cell. Unmerge before pasting.");
    operations.push(...setPlainText(next, id, values[cell.row - row]![cell.column - column]!, cell.id));
  }
  return operations;
}
