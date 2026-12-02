// Table formatting, the fill and borders of cells, and the size and structure of rows and columns. Used by the format
// panel and the format bubble.
import type { SlideCanvas } from "@ptica/canvas";
import {
  applyFillEdit,
  applyTablePreset,
  type CellBorderPatch,
  type Color,
  changeTableAxis,
  distributeTableAxis,
  type Fill,
  fitTableRows,
  locateElement,
  mergeTableCells,
  type Operation,
  resolveColor,
  sameJson,
  setTableCellSize,
  splitTableCell,
  TABLE_BORDER_DASHES,
  type TableBorderTarget,
  type TableElement,
  tableBorderFormat,
  tableBorderSides,
  tableCellAt,
  tableCellFormat,
} from "@ptica/core/engine";
import { colorEdit, enableColorAlpha, markColorMixed } from "./color-picker.ts";
import { iconSegments, type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { linePicker } from "./line-picker.ts";
import { propertyNumber } from "./property-controls.ts";
import { PropertyFields } from "./property-fields.ts";
import type { BubbleAction, TableCellControls } from "./selection-bubble.ts";
import { LINE_DASHES } from "./shape-properties.ts";

/** Style tab: the table preset, and the fill and borders of the selected cells, or of every cell when none are selected. */
export function tableStyleFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, targets: TableBorderTargets): void {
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
  const cells = new PropertyFields(parent, "セル");
  formatScope(cells, canvas, table);
  const { value: fill, mixed } = shownFill(canvas, table);
  const input = cells.input("cellFill", "セル背景", fill.kind === "solid" ? hexColor(canvas, fill.color) : "#ffffff", "color");
  input.dataset.colorNone = "塗りなし";
  if (fill.kind === "none") input.dataset.empty = "true";
  enableColorAlpha(input, fill.kind === "solid" ? fill.color : undefined);
  if (mixed) markColorMixed(input);
  cells.onChange((event) => {
    const edit = colorEdit(event, input);
    if (edit) canvas.setCellStyle(table.id, (cell) => ({ fill: applyFillEdit(cell.fill, edit) }));
  });
  tableBorderFields(new PropertyFields(parent, "罫線"), canvas, table, targets, true);
}

const hexColor = (canvas: SlideCanvas, color: Color) => `#${resolveColor(color, canvas.themedDeck().theme)}`;

/**
 * The fill the editor shows for the cells that formatting applies to: that of the focused cell, or of the first cell of
 * the range. It is mixed when those cells differ in it.
 */
function shownFill(canvas: SlideCanvas, table: TableElement): { value: Fill; mixed: boolean } {
  const range = canvas.formatRange(table);
  const focus = canvas.cellSelection?.tableId === table.id ? canvas.cellSelection.focus : undefined;
  const shown = (table.cells.find((cell) => cell.id === focus) ?? tableCellAt(table, range.row, range.column)!).fill;
  const cells = table.cells.filter(
    (cell) =>
      cell.row >= range.row &&
      cell.row < range.row + range.rowSpan &&
      cell.column >= range.column &&
      cell.column < range.column + range.columnSpan,
  );
  return { value: shown, mixed: cells.some((cell) => !sameJson(cell.fill, shown)) };
}

/**
 * Says which cells the formatting below applies to. Right after a table is inserted, its frame looks selected while
 * its first cell is selected too, so without this the fields seem to format the whole table. When cells are selected,
 * a button selects the whole table instead.
 */
function formatScope(fields: PropertyFields, canvas: SlideCanvas, table: TableElement): void {
  const doc = fields.parent.ownerDocument;
  const range = canvas.formatRange(table);
  const selected = canvas.cellRange(table) !== undefined;
  const row = doc.createElement("div");
  row.className = "pg-table-scope";
  const text = doc.createElement("span");
  text.textContent = `${selected ? "対象: 選択したセル" : "対象: 表全体"}（${range.rowSpan}行×${range.columnSpan}列）`;
  row.append(text);
  if (selected) {
    const button = doc.createElement("button");
    button.type = "button";
    button.textContent = "表全体を選択";
    button.title = "セルの選択を外し、表のすべてのセルを対象にする";
    button.onclick = () => {
      canvas.stopEditing();
      canvas.select([table.id]);
    };
    row.append(button);
  }
  fields.parent.append(row);
}

/** The edge groups a border change can apply to, laid out as a 3×3 grid like PowerPoint's Borders menu. */
const TABLE_BORDER_TARGET_ITEMS: Record<TableBorderTarget, { icon: PropertyIconName; label: string }> = {
  all: { icon: "borderAll", label: "格子" },
  outside: { icon: "borderOutside", label: "外枠" },
  inside: { icon: "borderInside", label: "内側" },
  top: { icon: "borderTop", label: "上罫線" },
  bottom: { icon: "borderBottom", label: "下罫線" },
  insideHorizontal: { icon: "borderInsideHorizontal", label: "横罫線（内側）" },
  left: { icon: "borderLeft", label: "左罫線" },
  right: { icon: "borderRight", label: "右罫線" },
  insideVertical: { icon: "borderInsideVertical", label: "縦罫線（内側）" },
};

/**
 * Remembers which edges border changes apply to while the same cells stay selected. The panel and the bubble share
 * one, so that both show the same choice. A different selection starts again from all edges.
 */
export class TableBorderTargets {
  #key = "";
  #target: TableBorderTarget = "all";
  get(key: string): TableBorderTarget {
    if (key !== this.#key) {
      this.#key = key;
      this.#target = "all";
    }
    return this.#target;
  }
  set(key: string, target: TableBorderTarget): void {
    this.#key = key;
    this.#target = target;
  }
}

/** The range formatting applies to, the chosen edges and their current borders. */
function borderState(canvas: SlideCanvas, table: TableElement, targets: TableBorderTargets) {
  const range = canvas.formatRange(table);
  const key = `${table.id}:${range.row}:${range.column}:${range.rowSpan}:${range.columnSpan}`;
  let target = targets.get(key);
  let format = tableBorderFormat(table, range, target);
  // The range no longer has the chosen edges, for example after its rows were merged.
  if (!format) {
    target = "all";
    targets.set(key, target);
    format = tableBorderFormat(table, range, target)!;
  }
  return { range, key, target, format };
}

const TABLE_DASHES = TABLE_BORDER_DASHES.map((dash) => [dash, LINE_DASHES.find(([value]) => value === dash)?.[1] ?? dash] as const);

/**
 * Border fields for the cells formatting applies to: which edges to change, then the color, width and dash of those
 * edges. Each field shows the current value of the chosen edges, or 混在 when they differ, and changes them at once.
 * The bubble shows its color as a swatch of its own, so it leaves the color field out.
 */
function tableBorderFields(
  fields: PropertyFields,
  canvas: SlideCanvas,
  table: TableElement,
  targets: TableBorderTargets,
  withColor: boolean,
): void {
  const doc = fields.parent.ownerDocument;
  const { range, key, target, format } = borderState(canvas, table, targets);
  const choice = fields.select(
    "borderTarget",
    "罫線の適用先",
    Object.entries(TABLE_BORDER_TARGET_ITEMS).map(([value, item]) => [value, item.label] as const),
    target,
  );
  choice.closest("label")!.classList.add("pg-field-wide");
  const grid = iconSegments(choice, TABLE_BORDER_TARGET_ITEMS);
  grid.classList.add("pg-border-targets");
  for (const button of grid.querySelectorAll<HTMLButtonElement>("button[data-value]")) {
    button.disabled = !tableBorderSides(table, range, button.dataset.value as TableBorderTarget).length;
    if (button.disabled) button.title = `${button.title}（選択したセルにはこの罫線がありません）`;
  }
  // Like PowerPoint's No Border, but for the chosen edges: with 格子 chosen it removes every line of the cells.
  const none = doc.createElement("button");
  none.type = "button";
  none.className = "pg-border-none";
  none.setAttribute("aria-label", "罫線なし");
  none.title = "選んだ辺の罫線をなくす";
  const noneText = doc.createElement("span");
  noneText.textContent = "罫線なし";
  none.append(propertyIcon(doc, "borderNone"), noneText);
  none.onclick = () => canvas.setCellBorders(table.id, target, { paint: { kind: "none" } });
  const targetRow = doc.createElement("span");
  targetRow.className = "pg-border-target-row";
  grid.replaceWith(targetRow);
  targetRow.append(grid, none);
  let color: HTMLInputElement | undefined;
  if (withColor) {
    color = fields.input("borderColor", "罫線色", format.color.value ? hexColor(canvas, format.color.value) : "#000000", "color");
    color.dataset.colorNone = "線なし";
    if (!format.color.value) color.dataset.empty = "true";
    enableColorAlpha(color, format.color.value ?? undefined);
    if (format.color.mixed) markColorMixed(color);
  }
  const width = fields.input("borderWidth", "罫線(pt)", format.width.mixed ? "" : format.width.value / 12700, "number");
  width.min = "0";
  if (format.width.mixed) {
    width.placeholder = "混在";
    width.dataset.mixed = "true";
  }
  const dash = fields.select("borderDash", "罫線の線種", TABLE_DASHES, format.dash.value);
  dash.closest("label")!.classList.add("pg-field-wide");
  if (format.dash.mixed) {
    const mixed = doc.createElement("option");
    mixed.value = "";
    mixed.textContent = "混在";
    mixed.disabled = true;
    dash.prepend(mixed);
    mixed.selected = true;
  }
  linePicker(dash, "dash");
  fields.onChange((event) => {
    if (event.target === choice) {
      // The change event also redraws the panel and the bubble, which then show the newly chosen edges.
      targets.set(key, choice.value as TableBorderTarget);
      return;
    }
    const paint = color && colorEdit(event, color);
    if (paint) canvas.setCellBorders(table.id, target, { paint });
    else if (event.target === width && width.value.trim())
      canvas.setCellBorders(table.id, target, { width: Math.round(propertyNumber(width) * 12700) });
    else if (event.target === dash && dash.value)
      canvas.setCellBorders(table.id, target, { dash: dash.value as NonNullable<CellBorderPatch["dash"]> });
  });
}

/** Fill and border controls of the selected cells for the bubble. */
export function tableCellControls(canvas: SlideCanvas, table: TableElement, targets: TableBorderTargets): TableCellControls {
  const { target, format } = borderState(canvas, table, targets);
  return {
    fill: shownFill(canvas, table),
    setFill: (edit) => canvas.setCellStyle(table.id, (cell) => ({ fill: applyFillEdit(cell.fill, edit) })),
    border: format.color,
    setBorderColor: (paint) => canvas.setCellBorders(table.id, target, { paint }),
    borderIcon: TABLE_BORDER_TARGET_ITEMS[target].icon,
    borderOptions: (panel) => {
      const fields = new PropertyFields(panel);
      formatScope(fields, canvas, table);
      tableBorderFields(fields, canvas, table, targets, false);
    },
  };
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
