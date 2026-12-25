import {
  applyOperation,
  changeTableAxis,
  type createFrame,
  createTable,
  createTextBody,
  createTextStyle,
  type Deck,
  locateElement,
  type Operation,
  type TableElement,
} from "@ptica/core/engine";
import { clipboardHtmlRoot, parseClipboardHtml } from "@ptica/text-editor";
import { Refusal } from "./failure.ts";

/** The most rows and columns of a table. */
export const MAX_AXIS = 100;
const tooLarge = () => new Refusal("table-too-large", "A table has at most 100 rows and 100 columns.");

/**
 * The table that HTML holds, or undefined when it is none that a table of Ptica can show: words around it would be lost,
 * and tables inside its cells or cells over each other would not come out whole.
 */
export function parseClipboardTable(
  doc: Document,
  html: string,
  id: string,
  frame: ReturnType<typeof createFrame>,
  document?: string,
): TableElement | undefined {
  const root = clipboardHtmlRoot(doc, html),
    table = root?.querySelector("table");
  if (!table || table.querySelector("table")) return;
  const rows = [...table.querySelectorAll("tr")];
  const words = (node: Node) => (node.textContent ?? "").replace(/\s/g, "").length;
  if (!rows.length || words(root!) > words(table)) return;
  if (rows.length > MAX_AXIS) throw tooLarge();
  const occupied = new Set<string>();
  const cells: { row: number; column: number; rowSpan: number; columnSpan: number; node: HTMLTableCellElement }[] = [];
  let columns = 0;
  for (const [row, node] of rows.entries()) {
    let column = 0;
    for (const cell of [...node.children].filter((el) => el.matches("td,th")) as HTMLTableCellElement[]) {
      while (occupied.has(`${row}:${column}`)) column++;
      const rowSpan = cell.rowSpan === 0 ? rows.length - row : cell.rowSpan,
        columnSpan = cell.colSpan;
      if (column + columnSpan > MAX_AXIS) throw tooLarge();
      if (row + rowSpan > rows.length) return;
      for (let r = row; r < row + rowSpan; r++)
        for (let c = column; c < column + columnSpan; c++) {
          const key = `${r}:${c}`;
          if (occupied.has(key)) return;
          occupied.add(key);
        }
      cells.push({ row, column, rowSpan, columnSpan, node: cell });
      column += columnSpan;
      columns = Math.max(columns, column);
    }
  }
  if (!columns) return;
  const result = createTable(id, frame, rows.length, columns);
  const origins = new Map(cells.map((c) => [`${c.row}:${c.column}`, c]));
  result.cells = result.cells.flatMap((cell) => {
    const key = `${cell.row}:${cell.column}`,
      source = origins.get(key);
    if (!source) return occupied.has(key) ? [] : [cell];
    return [
      {
        ...cell,
        rowSpan: source.rowSpan,
        columnSpan: source.columnSpan,
        text: createTextBody(
          parseClipboardHtml(doc, source.node.outerHTML, createTextStyle({ bold: source.node.tagName === "TH" }), document),
        ),
      },
    ];
  });
  return result;
}

/** 対象範囲を丸ごと置き換える。範囲外まで結合されているセルは壊さない。 */
export function pasteClipboardTable(deck: Deck, id: string, row: number, column: number, source: TableElement): Operation[] {
  const operations: Operation[] = [];
  let target = locateElement(deck, id)?.element;
  if (target?.type !== "table") throw new Refusal("no-target-table", `The paste target is not a table: ${id}`);
  const bottom = row + source.rows.length,
    right = column + source.columns.length;
  if (bottom > MAX_AXIS || right > MAX_AXIS) throw tooLarge();
  const add = (ops: Operation[]) => {
    for (const op of ops) {
      deck = applyOperation(deck, op).deck;
      operations.push(op);
    }
  };
  while (target.rows.length < bottom) {
    add(changeTableAxis(deck, id, "row", target.rows.length, "insert"));
    target = locateElement(deck, id)!.element as TableElement;
  }
  while (target.columns.length < right) {
    add(changeTableAxis(deck, id, "column", target.columns.length, "insert"));
    target = locateElement(deck, id)!.element as TableElement;
  }
  const outside = target.cells.filter((cell) => {
    const intersects = cell.row < bottom && cell.row + cell.rowSpan > row && cell.column < right && cell.column + cell.columnSpan > column;
    if (intersects && (cell.row < row || cell.column < column || cell.row + cell.rowSpan > bottom || cell.column + cell.columnSpan > right))
      throw new Refusal("merged-cells-outside", "A merged cell reaches outside the pasted range.");
    return !intersects;
  });
  const imported = source.cells.map((cell) => ({
    ...cell,
    id: `${id.slice(0, 60)}.paste-${crypto.randomUUID()}`,
    row: cell.row + row,
    column: cell.column + column,
  }));
  add([
    {
      type: "setElementProps",
      elementId: id,
      props: { cells: [...outside, ...imported].sort((a, b) => a.row - b.row || a.column - b.column) },
    },
  ]);
  return operations;
}
