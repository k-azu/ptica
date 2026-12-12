import type { TableElement, TableRange } from "@ptica/core/app-api";

export class ElementSelection {
  #ids: string[] = [];
  get ids(): string[] {
    return [...this.#ids];
  }
  set(ids: readonly string[]): void {
    this.#ids = [...new Set(ids)];
  }
  toggle(id: string): void {
    this.set(this.#ids.includes(id) ? this.#ids.filter((value) => value !== id) : [...this.#ids, id]);
  }
  clear(): void {
    this.#ids = [];
  }
}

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
