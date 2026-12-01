// 表の書式・セルの塗りと罫線・行と列の寸法と構造の操作。書式パネルと書式バブルで使う。
import type { SlideCanvas } from "@ptica/canvas";
import {
  applyFillEdit,
  applyTablePreset,
  type Color,
  changeTableAxis,
  distributeTableAxis,
  fitTableRows,
  locateElement,
  mergeTableCells,
  type Operation,
  patchCellBorders,
  resolveColor,
  setTableCellSize,
  splitTableCell,
  type TableElement,
  tableCellFormat,
} from "@ptica/core/engine";
import { colorEdit, enableColorAlpha } from "./color-picker.ts";
import { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { propertyNumber } from "./property-controls.ts";
import { PropertyFields } from "./property-fields.ts";
import type { BubbleAction } from "./selection-bubble.ts";

/** スタイルのタブ: 表の書式と、選択中のセルの塗り・罫線。 */
export function tableStyleFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement): void {
  const fields = new PropertyFields(parent, "表");
  fields.select(
    "preset",
    "表の書式",
    [
      ["plain", "白地"],
      ["header", "見出し付き"],
      ["banded", "見出しと縞模様"],
    ],
    "header",
  );
  fields.onChange(() =>
    canvas.editStructure(
      () => applyTablePreset(canvas.editor.deck, table.id, fields.value("preset") as "plain" | "header" | "banded"),
      "表の書式",
    ),
  );
  cellStyleFields(parent, canvas, table);
}

function cellStyleFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement): void {
  const focus = canvas.cellSelection?.focus;
  const format = focus ? tableCellFormat(table, focus) : null;
  if (!format) return;
  const theme = () => canvas.themedDeck().theme;
  const fields = new PropertyFields(parent, "セル");
  const color = (value: Color) => `#${resolveColor(value, theme())}`;
  const fill = fields.input("cellFill", "セル背景", format.fillColor ? color(format.fillColor) : "#ffffff", "color");
  const border = fields.input("cellBorder", "罫線色", format.borderColor ? color(format.borderColor) : "#000000", "color");
  fill.dataset.colorNone = "塗りなし";
  if (format.cell.fill.kind === "none") fill.dataset.empty = "true";
  enableColorAlpha(fill, format.fillColor ?? undefined);
  enableColorAlpha(border, format.borderColor ?? undefined);
  const weight = fields.input("cellWeight", "罫線(pt)", format.borderWidth / 12700, "number");
  weight.min = "0";
  fields.onChange((event) => {
    const fillEdit = colorEdit(event, fill);
    if (fillEdit) canvas.setCellStyle(table.id, (cell) => ({ fill: applyFillEdit(cell.fill, fillEdit) }));
    const borderEdit = colorEdit(event, border);
    if (borderEdit || event.target === weight) {
      const patch = borderEdit ? { paint: borderEdit } : { width: Math.round(Number(weight.value) * 12700) };
      canvas.setCellStyle(table.id, (cell) => ({ borders: patchCellBorders(cell.borders, patch) }));
    }
  });
}

/** 配置のタブ: 行と列。書式バブルを出さないときは、構造の操作もここに並べる。 */
export function tablePropertyFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, bubble: boolean): void {
  const focus = canvas.cellSelection?.focus;
  const format = focus ? tableCellFormat(table, focus) : null;
  if (!format && bubble) return;
  const fields = new PropertyFields(parent, "行と列");
  if (!bubble) {
    const doc = parent.ownerDocument;
    const row = doc.createElement("div");
    row.className = "pg-icon-row pg-icon-row-wrap";
    row.setAttribute("role", "group");
    row.setAttribute("aria-label", "表の操作");
    for (const action of tableActions(canvas, table)) {
      const node = doc.createElement("button");
      node.className = "pg-icon-action";
      node.type = "button";
      node.setAttribute("aria-label", action.label);
      node.title = action.label;
      node.append(propertyIcon(doc, action.icon));
      node.onclick = action.run;
      row.append(node);
    }
    fields.parent.append(row);
  }
  if (!format) return;
  const width = fields.input("columnWidth", "列幅(cm)", format.columnWidth / 360000, "number");
  const height = fields.input("rowHeight", "行高(cm)", format.rowHeight / 360000, "number");
  for (const input of [width, height]) {
    input.step = "0.1";
    input.min = "0.1";
  }
  fields.onChange(() =>
    canvas.editStructure(
      () =>
        setTableCellSize(table, format.cell.id, {
          width: Math.round(propertyNumber(width) * 360000),
          height: Math.round(propertyNumber(height) * 360000),
        }),
      "セルの寸法変更",
    ),
  );
}

/** 表の構造の操作。書式バブル（表の操作）と、バブルを出さないときの書式パネルで共通に使う。 */
export function tableActions(canvas: SlideCanvas, table: TableElement): BubbleAction[] {
  const range = canvas.cellRange(table);
  const cell = table.cells.find((c) => c.id === canvas.cellSelection?.focus);
  const action = (label: string, icon: PropertyIconName, run: () => Operation[], separate = false): BubbleAction => ({
    label,
    icon,
    separate,
    run: () => {
      if (canvas.busy) return;
      canvas.stopEditing();
      try {
        canvas.execute(run(), label);
      } catch (error) {
        canvas.setStatus((error as Error).message, true);
      }
    },
  });
  const current = () => locateElement(canvas.editor.deck, table.id)?.element as TableElement;
  const actions: BubbleAction[] = [
    action("内容に合わせて行高を調整", "fitRows", () => fitTableRows(canvas.editor.deck, table.id, canvas.measureTable(current()), "fit")),
    action("行高を均等に", "distributeRows", () =>
      distributeTableAxis(canvas.editor.deck, table.id, "row", range?.row ?? 0, range?.rowSpan ?? table.rows.length),
    ),
    action("列幅を均等に", "distributeColumns", () =>
      distributeTableAxis(canvas.editor.deck, table.id, "column", range?.column ?? 0, range?.columnSpan ?? table.columns.length),
    ),
  ];
  if (!range || !cell) return actions;
  actions.push(
    action("セルを結合", "mergeCells", () => mergeTableCells(canvas.editor.deck, table.id, range), true),
    action("結合を解除", "splitCell", () => splitTableCell(canvas.editor.deck, table.id, cell.id)),
  );
  for (const [axis, label, index, span, before, after, remove] of [
    ["row", "行", cell.row, cell.rowSpan, "rowAbove", "rowBelow", "deleteRow"],
    ["column", "列", cell.column, cell.columnSpan, "columnLeft", "columnRight", "deleteColumn"],
  ] as const)
    actions.push(
      action(`${label}を前に追加`, before, () => changeTableAxis(canvas.editor.deck, table.id, axis, index, "insert"), true),
      action(`${label}を後に追加`, after, () => changeTableAxis(canvas.editor.deck, table.id, axis, index + span, "insert")),
      action(`${label}を削除`, remove, () => changeTableAxis(canvas.editor.deck, table.id, axis, index, "delete")),
    );
  return actions;
}
