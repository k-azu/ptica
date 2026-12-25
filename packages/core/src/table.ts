import { applyOperation, locateElement, OperationError } from "./apply.ts";
import type { Operation, SettableElementProps } from "./drawing-operations.ts";
import type { Deck, Frame, TableCell, TableElement } from "./drawing-view.ts";
import { documentIds, uniqueId } from "./element-traits.ts";
import { createParagraph, createTextBody, createTextStyle, DEFAULT_LINE_WIDTH } from "./factory.ts";
import { styleAt, textLength } from "./text.ts";

function emptyCell(id: string, row: number, column: number, header = false): TableCell {
  const line = { kind: "solid", color: { kind: "theme", value: "dk1" }, width: DEFAULT_LINE_WIDTH, dash: "solid" } as const;
  return {
    id,
    row,
    column,
    rowSpan: 1,
    columnSpan: 1,
    text: createTextBody([createParagraph([], { endStyle: createTextStyle({ bold: header }) })]),
    fill: header ? { kind: "solid", color: { kind: "rgb", value: "E8E8E8" } } : { kind: "none" },
    borders: { left: line, top: line, right: line, bottom: line },
  };
}

function blankCellWithFormat(id: string, row: number, column: number, source: TableCell): TableCell {
  const { link: _link, ...endStyle } = styleAt(source.text, 0);
  const { autofit } = source.text;
  return {
    id,
    row,
    column,
    rowSpan: 1,
    columnSpan: 1,
    fill: source.fill,
    borders: source.borders,
    text: {
      ...source.text,
      autofit: autofit.kind === "shrinkText" ? { kind: "shrinkText" } : autofit,
      paragraphs: [{ ...source.text.paragraphs[0]!, inlines: [], bullet: { kind: "none" }, endStyle }],
    },
  };
}

/** 列の追加は同じ行、行の追加は同じ列から選ぶ。同じ距離なら左または上を優先する。 */
function axisFormatSources(table: TableElement, axis: "row" | "column", index: number): Map<number, TableCell> {
  const sources = new Map<number, TableCell>();
  const cross = axis === "row" ? "column" : "row";
  const span = axis === "row" ? "rowSpan" : "columnSpan";
  const distance = (cell: TableCell) => Math.max(0, cell[axis] - index, index - (cell[axis] + cell[span]));
  for (const cell of table.cells) {
    const previous = sources.get(cell[cross]);
    if (!previous || distance(cell) < distance(previous) || (distance(cell) === distance(previous) && cell[axis] < previous[axis]))
      sources.set(cell[cross], cell);
  }
  return sources;
}

/** 端数を分配し、整数の行列寸法の合計を枠の寸法に一致させる。 */
function partition(total: number, count: number, minimum = 1): number[] {
  if (!Number.isInteger(total) || !Number.isInteger(count) || count < 1 || count > 100 || total < count * minimum)
    throw new OperationError("invalid-table", "Specify 1–100 rows and columns and integer dimensions at least as large as their counts.");
  return Array.from({ length: count }, (_, i) => Math.floor((total * (i + 1)) / count) - Math.floor((total * i) / count));
}

export function createTable(id: string, frame: Frame, rows = 3, columns = 3): TableElement {
  const columnWidths = partition(frame.cx, columns);
  const rowHeights = partition(frame.cy, rows);
  return {
    type: "table",
    id,
    name: `Table ${id}`,
    description: "",
    role: "none",
    frame,
    columns: columnWidths.map((width, i) => ({ id: `${id.slice(0, 100)}.col${i}`, width })),
    rows: rowHeights.map((height, i) => ({ id: `${id.slice(0, 100)}.row${i}`, height })),
    cells: rowHeights.flatMap((_, row) =>
      columnWidths.map((_, column) => emptyCell(`${id.slice(0, 100)}.r${row}c${column}`, row, column, row === 0)),
    ),
  };
}

/** 格子位置を覆うセル。結合領域のどこを指定しても左上のセルを返す。 */
export function tableCellAt(table: TableElement, row: number, column: number): TableCell | undefined {
  return table.cells.find((c) => row >= c.row && row < c.row + c.rowSpan && column >= c.column && column < c.column + c.columnSpan);
}

export function tableCellFrame(table: TableElement, cell: TableCell): { x: number; y: number; cx: number; cy: number } {
  const sum = (values: number[]) => values.reduce((a, b) => a + b, 0);
  return {
    x: sum(table.columns.map((c) => c.width).slice(0, cell.column)),
    y: sum(table.rows.map((r) => r.height).slice(0, cell.row)),
    cx: sum(table.columns.map((c) => c.width).slice(cell.column, cell.column + cell.columnSpan)),
    cy: sum(table.rows.map((r) => r.height).slice(cell.row, cell.row + cell.rowSpan)),
  };
}

function requireTable(deck: Deck, id: string): TableElement {
  const el = locateElement(deck, id)?.element;
  if (el?.type !== "table") throw new OperationError("invalid-target", `Table not found: ${id}`);
  return el;
}

/**
 * Sets only the properties that change. Resizing a row or column leaves the cell array alone, so on rebase it does not
 * conflict with edits to cell text (a change to the cell array conflicts with every edit to the same table). The cells are
 * compared in reading order, so a table whose stored order differs keeps that order until its cells really change.
 */
function update(
  table: TableElement,
  cells: TableCell[],
  columnWidths = table.columns.map((c) => c.width),
  rowHeights = table.rows.map((r) => r.height),
  columnIds = table.columns.map((c) => c.id),
  rowIds = table.rows.map((r) => r.id),
): Operation[] {
  const oldColumns = new Map(table.columns.map((c) => [c.id, c]));
  const oldRows = new Map(table.rows.map((r) => [r.id, r]));
  const byPosition = (a: TableCell, b: TableCell) => a.row - b.row || a.column - b.column;
  const sorted = cells.toSorted(byPosition);
  const same = <T>(a: readonly T[], b: readonly T[]) => a.length === b.length && a.every((value, i) => value === b[i]);
  const frame = { ...table.frame, cx: columnWidths.reduce((a, b) => a + b, 0), cy: rowHeights.reduce((a, b) => a + b, 0) };
  const props: SettableElementProps = {
    ...(same(sorted, table.cells.toSorted(byPosition)) ? {} : { cells: sorted }),
    ...(same(
      columnWidths,
      table.columns.map((c) => c.width),
    ) &&
    same(
      columnIds,
      table.columns.map((c) => c.id),
    )
      ? {}
      : { columns: columnWidths.map((width, i) => ({ ...oldColumns.get(columnIds[i]!), id: columnIds[i]!, width })) }),
    ...(same(
      rowHeights,
      table.rows.map((r) => r.height),
    ) &&
    same(
      rowIds,
      table.rows.map((r) => r.id),
    )
      ? {}
      : { rows: rowHeights.map((height, i) => ({ ...oldRows.get(rowIds[i]!), id: rowIds[i]!, height })) }),
    ...(frame.cx === table.frame.cx && frame.cy === table.frame.cy ? {} : { frame }),
  };
  return Object.keys(props).length ? [{ type: "setElementProps", elementId: table.id, props }] : [];
}

export interface TableRange {
  row: number;
  column: number;
  rowSpan: number;
  columnSpan: number;
}

/** 長方形全体を結合する。既存の結合セルを部分的に切る指定は拒否する。文字は行・列順に段落として連結する。 */
export function mergeTableCells(deck: Deck, id: string, range: TableRange): Operation[] {
  const table = requireTable(deck, id);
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
    throw new OperationError("invalid-range", "Merge range outside the table.");
  const selected = table.cells.filter(
    (c) => c.row < row + rowSpan && c.row + c.rowSpan > row && c.column < column + columnSpan && c.column + c.columnSpan > column,
  );
  if (
    selected.some(
      (c) => c.row < row || c.column < column || c.row + c.rowSpan > row + rowSpan || c.column + c.columnSpan > column + columnSpan,
    )
  )
    throw new OperationError("invalid-range", "Cannot merge part of an already merged cell.");
  const first = tableCellAt(table, row, column)!;
  const paragraphs = selected
    .toSorted((a, b) => a.row - b.row || a.column - b.column)
    .filter((c) => textLength(c.text) > 0)
    .flatMap((c) => c.text.paragraphs);
  const merged: TableCell = {
    ...first,
    rowSpan,
    columnSpan,
    text: { ...first.text, paragraphs: paragraphs.length ? paragraphs : first.text.paragraphs },
  };
  return update(table, [...table.cells.filter((c) => !selected.includes(c)), merged]);
}

function idGenerator(deck: Deck, reserved: string[] = [], prefix = "cell"): () => string {
  // 文書全体のIDを避ける。削除したセルの復元は逆操作が保持する。
  const ids = documentIds(deck);
  for (const id of reserved) ids.add(id);
  prefix = prefix.slice(0, 100);
  // Numbering goes on after the last ID, so the IDs of many new cells do not test the same numbers again.
  let n = 0;
  return () => uniqueId(ids, () => `${prefix}-${n++}`);
}

/** 結合を解除する。結合中の文字は左上に残し、新しいセルは空にする。Undoは結合前の全文字・書式を復元する。 */
export function splitTableCell(deck: Deck, id: string, cellId: string): Operation[] {
  const table = requireTable(deck, id);
  const cell = table.cells.find((c) => c.id === cellId);
  if (!cell) throw new OperationError("not-found", "Cell to unmerge not found.");
  const nextId = idGenerator(deck);
  const cells = table.cells.filter((c) => c !== cell);
  const { metadata: _metadata, ...withoutMetadata } = cell;
  for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
    for (let c = cell.column; c < cell.column + cell.columnSpan; c++) {
      const first = r === cell.row && c === cell.column;
      cells.push({
        ...(first ? cell : withoutMetadata),
        id: first ? cell.id : nextId(),
        row: r,
        column: c,
        rowSpan: 1,
        columnSpan: 1,
        text: first ? cell.text : { ...cell.text, paragraphs: [createParagraph([], { endStyle: cell.text.paragraphs[0]!.endStyle })] },
      });
    }
  return update(table, cells);
}

/** 行・列を挿入／削除する。結合領域内への挿入は結合を拡張し、削除は縮小する。左上の削除でも残る結合セルの文字を維持する。 */
export function planTableAxisChange(
  deck: Deck,
  id: string,
  axis: "row" | "column",
  index: number,
  action: "insert" | "delete",
  size?: number,
  insertedId?: string,
  insertedCellIds?: readonly string[],
): Operation[] {
  const table = requireTable(deck, id);
  const values = [...(axis === "row" ? table.rows.map((r) => r.height) : table.columns.map((c) => c.width))];
  if (
    !Number.isInteger(index) ||
    index < 0 ||
    index > values.length - (action === "delete" ? 1 : 0) ||
    (action === "delete" && values.length === 1) ||
    (action === "insert" && values.length === 100)
  )
    throw new OperationError("invalid-range", "Invalid row or column position or count (1–100).");
  const span = axis === "row" ? "rowSpan" : "columnSpan";
  const cells: TableCell[] = [];
  for (const original of table.cells) {
    const c = { ...original };
    if (action === "insert") {
      if (c[axis] >= index) c[axis]++;
      else if (c[axis] + c[span] > index) c[span]++;
    } else {
      if (c[axis] > index) c[axis]--;
      else if (c[axis] + c[span] > index) {
        if (c[span] === 1) continue;
        c[span]--;
      }
    }
    cells.push(c);
  }
  if (action === "delete") values.splice(index, 1);
  else {
    const value = size ?? values[Math.min(index, values.length - 1)]!;
    if (!Number.isInteger(value) || value < (axis === "row" ? 0 : 1))
      throw new OperationError("invalid-range", "Row heights must be nonnegative integers and column widths must be positive integers.");
    values.splice(index, 0, value);
  }
  const columns = axis === "column" ? values : table.columns.map((c) => c.width);
  const rows = axis === "row" ? values : table.rows.map((r) => r.height);
  const nextId = idGenerator(deck, insertedId ? [insertedId] : [], `${id}.${axis}.cell`);
  const formats = action === "insert" ? axisFormatSources(table, axis, index) : undefined;
  const neighbor = Math.max(0, index - 1);
  let cellIndex = 0;
  if (action === "insert")
    for (let i = 0; i < (axis === "row" ? columns.length : rows.length); i++) {
      const row = axis === "row" ? index : i,
        column = axis === "column" ? index : i;
      if (!tableCellAt({ ...table, cells }, row, column)) {
        const cellId = insertedCellIds ? insertedCellIds[cellIndex] : nextId();
        if (!cellId) throw new OperationError("invalid-cell-ids", "Too few IDs for new cells.");
        // 起点となるセルがなければ、挿入位置に隣接する結合セルから書式を取る。
        const format = formats?.get(i) ?? (axis === "row" ? tableCellAt(table, neighbor, column) : tableCellAt(table, row, neighbor));
        cells.push(format ? blankCellWithFormat(cellId, row, column, format) : emptyCell(cellId, row, column));
        cellIndex++;
      }
    }
  if (insertedCellIds && cellIndex !== insertedCellIds.length)
    throw new OperationError("invalid-cell-ids", "The number of new cell IDs does not match.");
  const columnIds = table.columns.map((c) => c.id),
    rowIds = table.rows.map((r) => r.id);
  const ids = axis === "row" ? rowIds : columnIds;
  if (action === "delete") ids.splice(index, 1);
  else ids.splice(index, 0, insertedId ?? nextId());
  return update(table, cells, columns, rows, columnIds, rowIds);
}

export function planTableAxisResize(deck: Deck, id: string, axis: "row" | "column", index: number, size: number): Operation[] {
  const table = requireTable(deck, id);
  const values = [...(axis === "row" ? table.rows.map((r) => r.height) : table.columns.map((c) => c.width))];
  if (!Number.isInteger(index) || index < 0 || index >= values.length || !Number.isInteger(size) || size < (axis === "row" ? 0 : 1))
    throw new OperationError("invalid-range", "Invalid row or column position or size.");
  values[index] = size;
  return update(
    table,
    table.cells,
    axis === "column" ? values : table.columns.map((c) => c.width),
    axis === "row" ? values : table.rows.map((r) => r.height),
  );
}

export function setTableCellProps(
  deck: Deck,
  id: string,
  cellId: string | readonly string[],
  props: Partial<Pick<TableCell, "text" | "fill" | "borders">>,
): Operation[] {
  const table = requireTable(deck, id);
  const ids = new Set([cellId].flat());
  if ([...ids].some((id) => !table.cells.some((c) => c.id === id))) throw new OperationError("not-found", "Cell not found.");
  return update(
    table,
    table.cells.map((c) => (ids.has(c.id) ? { ...c, ...props } : c)),
  );
}

/** 計測済みのセル高（EMU）に行を合わせる。growは縮小せず、fitは明示した再調整用。 */
export function fitTableRows(deck: Deck, id: string, heights: Record<string, number>, mode: "grow" | "fit" = "grow"): Operation[] {
  const table = requireTable(deck, id);
  const rows = mode === "grow" ? [...table.rows.map((r) => r.height)] : table.rows.map((r) => r.height).map(() => 1);
  for (const cell of table.cells.toSorted((a, b) => a.rowSpan - b.rowSpan || a.row - b.row || a.column - b.column)) {
    const height = heights[cell.id];
    if (!Number.isSafeInteger(height) || height! < 1) throw new OperationError("invalid-size", `Invalid measured cell height: ${cell.id}`);
    const current = rows.slice(cell.row, cell.row + cell.rowSpan).reduce((a, b) => a + b, 0);
    const deficit = height! - current;
    // 結合セルの不足分を、その結合が覆う行に均等に加える。後続の制約も単調に満たす。
    if (deficit > 0)
      for (let i = 0; i < cell.rowSpan; i++)
        rows[cell.row + i]! += Math.floor((deficit * (i + 1)) / cell.rowSpan) - Math.floor((deficit * i) / cell.rowSpan);
  }
  if (rows.every((value, i) => value === table.rows.map((r) => r.height)[i])) return [];
  return update(
    table,
    table.cells,
    table.columns.map((c) => c.width),
    rows,
  );
}

/** 指定した連続行・列の合計寸法を保って均等にする。 */
export function distributeTableAxis(deck: Deck, id: string, axis: "row" | "column", start = 0, count?: number): Operation[] {
  const table = requireTable(deck, id);
  const values = [...(axis === "row" ? table.rows.map((r) => r.height) : table.columns.map((c) => c.width))];
  count ??= values.length - start;
  if (!Number.isInteger(start) || !Number.isInteger(count) || start < 0 || count < 1 || start + count > values.length)
    throw new OperationError("invalid-range", "Distribution range outside the table.");
  values.splice(
    start,
    count,
    ...partition(
      values.slice(start, start + count).reduce((a, b) => a + b, 0),
      count,
      axis === "row" ? 0 : 1,
    ),
  );
  return update(
    table,
    table.cells,
    axis === "column" ? values : table.columns.map((c) => c.width),
    axis === "row" ? values : table.rows.map((r) => r.height),
  );
}

/** 表全体の枠を変更し、行高・列幅を元の比率で配分する。文字サイズ・結合は変えない。 */
export function resizeTable(deck: Deck, id: string, bounds: Pick<Frame, "x" | "y" | "cx" | "cy">): Operation[] {
  const table = requireTable(deck, id);
  const resizeHeight = bounds.cy !== table.frame.cy;
  if (
    ![bounds.x, bounds.y, bounds.cx, bounds.cy].every(Number.isSafeInteger) ||
    bounds.cx < table.columns.length ||
    (resizeHeight && bounds.cy < table.rows.length)
  )
    throw new OperationError(
      "invalid-size",
      "Use an integer table frame with width and height at least equal to the column and row counts.",
    );
  const scale = (values: number[], total: number): number[] => {
    let cumulative = 0,
      previous = 0;
    // 1EMUずつ確保してから残りを配分し、極端に狭い列でも0にしない。
    const weight = values.reduce((sum, value) => sum + Math.max(0, value - 1), 0);
    return values.map((value, i) => {
      cumulative += Math.max(0, value - 1);
      const end = weight
        ? Math.round(((total - values.length) * cumulative) / weight)
        : Math.floor(((total - values.length) * (i + 1)) / values.length);
      const size = 1 + end - previous;
      previous = end;
      return size;
    });
  };
  return [
    {
      type: "setElementProps",
      elementId: id,
      props: {
        frame: { ...table.frame, x: bounds.x, y: bounds.y, cx: bounds.cx, cy: bounds.cy },
        columns: scale(
          table.columns.map((c) => c.width),
          bounds.cx,
        ).map((width, i) => ({ ...table.columns[i]!, width })),
        ...(resizeHeight
          ? {
              rows: scale(
                table.rows.map((r) => r.height),
                bounds.cy,
              ).map((height, i) => ({ ...table.rows[i]!, height })),
            }
          : {}),
      },
    },
  ];
}

/** IDを対象にする行列操作。beforeId=nullは末尾。セルの座標は格子の順番を表す。 */
export function insertTableAxis(
  deck: Deck,
  id: string,
  axis: "row" | "column",
  axisId: string,
  beforeId: string | null,
  size: number,
): Operation[] {
  const table = requireTable(deck, id);
  const items = axis === "row" ? table.rows : table.columns;
  if (beforeId !== null && !items.some((item) => item.id === beforeId))
    throw new OperationError("not-found", "Insertion row or column not found.");
  const index = beforeId === null ? items.length : items.findIndex((item) => item.id === beforeId);
  const plan = planTableAxisChange(deck, id, axis, index, "insert", size, axisId);
  const changed = plan[0];
  const existing = new Set(table.cells.map((cell) => cell.id));
  const cellIds =
    changed?.type === "setElementProps" ? changed.props.cells!.filter((cell) => !existing.has(cell.id)).map((cell) => cell.id) : [];
  return [{ type: "insertTableAxis", elementId: id, axis, axisId, beforeId, size, cellIds }];
}
export function deleteTableAxis(deck: Deck, id: string, axis: "row" | "column", axisId: string): Operation[] {
  requireTable(deck, id);
  return [{ type: "deleteTableAxis", elementId: id, axis, axisId }];
}
export function resizeTableAxisById(deck: Deck, id: string, axis: "row" | "column", axisId: string, size: number): Operation[] {
  requireTable(deck, id);
  return [{ type: "setTableAxisSize", elementId: id, axis, axisId, size }];
}
/**
 * Inserts rows or columns before a position, or deletes them from it on. A merged cell around the position grows or
 * shrinks with them. A new one looks like the one before it, and has the size of the one at the position unless given.
 */
export function changeTableAxis(
  deck: Deck,
  id: string,
  axis: "row" | "column",
  index: number,
  action: "insert" | "delete",
  size?: number,
  count = 1,
): Operation[] {
  if (!Number.isInteger(count) || count < 1) throw new OperationError("invalid-range", "The number of rows or columns must be at least 1.");
  const operations: Operation[] = [];
  let current = deck;
  for (let i = 0; i < count; i++) {
    const change = changeOneTableAxis(current, id, axis, index, action, size);
    operations.push(...change);
    current = change.reduce((next, operation) => applyOperation(next, operation).deck, current);
  }
  return operations;
}
function changeOneTableAxis(
  deck: Deck,
  id: string,
  axis: "row" | "column",
  index: number,
  action: "insert" | "delete",
  size?: number,
): Operation[] {
  const table = requireTable(deck, id);
  const items = axis === "row" ? table.rows : table.columns;
  if (!Number.isInteger(index) || index < 0 || index > items.length - (action === "delete" ? 1 : 0))
    throw new OperationError("invalid-range", "Invalid row or column position.");
  planTableAxisChange(deck, id, axis, index, action, size);
  if (action === "delete") return deleteTableAxis(deck, id, axis, items[index]!.id);
  const defaultSize =
    axis === "row" ? table.rows[Math.min(index, items.length - 1)]!.height : table.columns[Math.min(index, items.length - 1)]!.width;
  return insertTableAxis(deck, id, axis, idGenerator(deck, [], `${id}.${axis}`)(), items[index]?.id ?? null, size ?? defaultSize);
}
export function resizeTableAxis(deck: Deck, id: string, axis: "row" | "column", index: number, size: number): Operation[] {
  const table = requireTable(deck, id);
  const item = (axis === "row" ? table.rows : table.columns)[index];
  if (!Number.isInteger(index) || !item || !Number.isSafeInteger(size) || size < (axis === "row" ? 0 : 1))
    throw new OperationError("invalid-range", "Invalid row or column position or size.");
  if (size === (axis === "row" ? table.rows[index]!.height : table.columns[index]!.width)) return [];
  return resizeTableAxisById(deck, id, axis, item.id, size);
}
