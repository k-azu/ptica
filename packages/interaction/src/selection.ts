import type { TableElement, TableRange } from "@ptica/core/app-api";

export function tableSelectionRange(table: TableElement, anchorId: string, focusId: string): TableRange | undefined {
  const a = table.cells.find((c) => c.id === anchorId),
    b = table.cells.find((c) => c.id === focusId);
  if (!a || !b) return;
  let row = Math.min(a.row, b.row),
    column = Math.min(a.column, b.column);
  let bottom = Math.max(a.row + a.rowSpan, b.row + b.rowSpan),
    right = Math.max(a.column + a.columnSpan, b.column + b.columnSpan);
  // 結合セルを一部だけ選択しない。交差する結合領域がすべて収まるまで範囲を広げる。
  let expanded: boolean;
  do {
    expanded = false;
    for (const cell of table.cells) {
      if (cell.row >= bottom || cell.row + cell.rowSpan <= row || cell.column >= right || cell.column + cell.columnSpan <= column) continue;
      const next = [
        Math.min(row, cell.row),
        Math.min(column, cell.column),
        Math.max(bottom, cell.row + cell.rowSpan),
        Math.max(right, cell.column + cell.columnSpan),
      ] as const;
      if (next[0] !== row || next[1] !== column || next[2] !== bottom || next[3] !== right) {
        [row, column, bottom, right] = next;
        expanded = true;
      }
    }
  } while (expanded);
  return { row, column, rowSpan: bottom - row, columnSpan: right - column };
}

/**
 * The cell next to a cell, counting merged cells as one: dx is 1 to the right, dy is 1 down, one of them 0. undefined at
 * the edge of the table.
 */
export function neighborCell(table: TableElement, cellId: string, dx: number, dy: number): string | undefined {
  const cell = table.cells.find((c) => c.id === cellId);
  if (!cell) return undefined;
  const row = dy > 0 ? cell.row + cell.rowSpan : cell.row + dy,
    column = dx > 0 ? cell.column + cell.columnSpan : cell.column + dx;
  return table.cells.find((c) => row >= c.row && row < c.row + c.rowSpan && column >= c.column && column < c.column + c.columnSpan)?.id;
}
