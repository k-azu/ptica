// Adding and deleting the rows and the columns of the selected table.
import { changeTableAxis } from "@ptica/core/engine";
import type { CanvasHost } from "./canvas-host.ts";
import { type TableAxisCommand, tableCommandName } from "./command-names.ts";
import type { MenuItem } from "./context-menu.ts";

export type TableAxis = "row" | "column";
type AxisHost = Pick<CanvasHost, "editor" | "editStructure">;

/** The most rows and columns of a table. */
const MAX_AXIS = 100;
const UNIT = { row: "行", column: "列" } as const;

const tooMany = (axis: TableAxis): string => `${UNIT[axis]}は${MAX_AXIS}${UNIT[axis]}までです`;

/** Adds rows or columns before a position of the table. */
export function insertTableAxis(h: AxisHost, tableId: string, axis: TableAxis, index: number, count = 1): void {
  h.editStructure(() => changeTableAxis(h.editor.deck, tableId, axis, index, "insert", undefined, count), {
    label: `${UNIT[axis]}を追加`,
  });
}

/** The commands for the rows and the columns of the selected cells. They add and delete as many as are selected. */
export function tableAxisCommands(h: AxisHost & Pick<CanvasHost, "selectedTable">): MenuItem[] {
  const selected = h.selectedTable();
  if (!selected) return [];
  const { table, range } = selected;
  return (
    [
      ["row", range.row, range.rowSpan, table.rows.length],
      ["column", range.column, range.columnSpan, table.columns.length],
    ] as const
  ).flatMap(([axis, start, count, total]) => {
    const command = (id: TableAxisCommand, refused: string | false, run: () => void): MenuItem => ({
      id,
      label: tableCommandName(id, count),
      run,
      ...(refused && { disabled: true, reason: refused }),
    });
    const unit = UNIT[axis];
    const full = total + count > MAX_AXIS && tooMany(axis);
    const remove = `delete-${axis}` as const;
    return [
      command(`${axis}-before`, full, () => insertTableAxis(h, table.id, axis, start, count)),
      command(`${axis}-after`, full, () => insertTableAxis(h, table.id, axis, start + count, count)),
      command(remove, count === total && `すべての${unit}は削除できません`, () =>
        h.editStructure(() => changeTableAxis(h.editor.deck, table.id, axis, start, "delete", undefined, count), {
          label: tableCommandName(remove, count),
        }),
      ),
    ];
  });
}
