// Table formatting, the fill and borders of cells, and the size and structure of rows and columns. Used by the format
// panel and the format bubble.
import type { SlideCanvas } from "@ptica/canvas";
import {
  applyColorEdit,
  applyFillEdit,
  applyTablePreset,
  type Color,
  changeTableAxis,
  distributeTableAxis,
  EMU_PER_POINT,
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
  type TableBorder,
  type TableBorderTarget,
  type TableElement,
  type TableRange,
  tableBorderSides,
  tableCellAt,
  tableCellFormat,
  themedDeck,
  wholeTableRange,
} from "@ptica/core/engine";
import { colorEdit, enableColorAlpha, markColorMixed } from "./color-picker.ts";
import { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { linePicker } from "./line-picker.ts";
import { propertyNumber } from "./property-controls.ts";
import { PropertyFields } from "./property-fields.ts";
import type { BubbleAction, TableCellControls } from "./selection-bubble.ts";
import { LINE_DASHES } from "./shape-properties.ts";
import { EMU_PER_CM } from "./units.ts";

/** The table as it is now. The one that a control was drawn from can be older. */
function currentTable(canvas: SlideCanvas, id: string): TableElement | undefined {
  const element = locateElement(canvas.editor.deck, id)?.element;
  return element?.type === "table" ? element : undefined;
}

/** Style tab: the table preset, and the fill and borders of the selected cells, or of every cell when none are selected. */
export function tableStyleFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, pen: TableBorderPen): void {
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
    canvas.editStructure(() => applyTablePreset(canvas.editor.deck, table.id, fields.value("preset") as "plain" | "header" | "banded"), {
      label: "表の書式",
    }),
  );
  const cells = new PropertyFields(parent, "セル");
  const { value: fill, mixed } = shownFill(canvas, table);
  const input = cells.input("cellFill", "セル背景", fill.kind === "solid" ? hexColor(canvas, fill.color) : "#ffffff", "color");
  input.dataset.colorNone = "塗りなし";
  if (fill.kind === "none") input.dataset.empty = "true";
  enableColorAlpha(input, fill.kind === "solid" ? fill.color : undefined);
  if (mixed) markColorMixed(input);
  cells.onChange((event) => {
    const edit = colorEdit(event, input);
    if (edit) canvas.tables.setCellStyle(table.id, (cell) => ({ fill: applyFillEdit(cell.fill, edit) }));
  });
  tableBorderFields(new PropertyFields(parent, "罫線"), canvas, table, pen, true);
}

const hexColor = (canvas: SlideCanvas, color: Color) =>
  `#${resolveColor(color, themedDeck(canvas.editor.deck, canvas.state.slideId).theme)}`;

/**
 * The fill the editor shows for the cells that formatting applies to: that of the focused cell, or of the first cell of
 * the range. It is mixed when those cells differ in it.
 */
function shownFill(canvas: SlideCanvas, table: TableElement): { value: Fill; mixed: boolean } {
  const range = canvas.tables.formatRange(table);
  const focus = canvas.state.cells?.tableId === table.id ? canvas.state.cells.focus : undefined;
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
 * The border buttons in the order they are laid out, five to a row like the borders menu of Google Sheets: groups of
 * edges first, then single sides and 罫線なし, which removes every line like PowerPoint's No Border.
 */
const TABLE_BORDER_BUTTONS: readonly { target: TableBorderTarget | "none"; icon: PropertyIconName; label: string }[] = [
  { target: "all", icon: "borderAll", label: "格子" },
  { target: "outside", icon: "borderOutside", label: "外枠" },
  { target: "inside", icon: "borderInside", label: "内側" },
  { target: "insideHorizontal", icon: "borderInsideHorizontal", label: "横罫線（内側）" },
  { target: "insideVertical", icon: "borderInsideVertical", label: "縦罫線（内側）" },
  { target: "top", icon: "borderTop", label: "上罫線" },
  { target: "bottom", icon: "borderBottom", label: "下罫線" },
  { target: "left", icon: "borderLeft", label: "左罫線" },
  { target: "right", icon: "borderRight", label: "右罫線" },
  { target: "none", icon: "borderNone", label: "罫線なし" },
];

type TableLine = Extract<TableBorder, { kind: "solid" }>;
const DEFAULT_LINE: TableLine = { kind: "solid", color: { kind: "rgb", value: "000000" }, width: EMU_PER_POINT, dash: "solid" };

/**
 * The line that the border buttons draw, like PowerPoint's pen. Until the author changes it, it is the first line of
 * the cells that formatting applies to, so that the buttons show which edges already have that line. Once changed, it
 * stays for other cells and tables too. The panel and the bubble share one.
 */
export class TableBorderPen {
  #line: TableLine | null = null;
  line(table: TableElement, range: TableRange): TableLine {
    if (this.#line) return this.#line;
    const cells = new Map(table.cells.map((cell) => [cell.id, cell]));
    const first = (within: TableRange) =>
      tableBorderSides(table, within, "all")
        .map(({ cellId, side }) => cells.get(cellId)!.borders[side])
        .find((border): border is TableLine => border.kind === "solid");
    return first(range) ?? first(wholeTableRange(table)) ?? DEFAULT_LINE;
  }
  change(table: TableElement, range: TableRange, change: Partial<Omit<TableLine, "kind">>): void {
    this.#line = { ...this.line(table, range), ...change };
  }
}

/** The widest table border, in points. PPTX writes each side as a:lnL and the like, whose ST_LineWidth allows 20116800 EMU. */
const MAX_BORDER_POINTS = 20116800 / EMU_PER_POINT;

const TABLE_DASHES = TABLE_BORDER_DASHES.map((dash) => [dash, LINE_DASHES.find(([value]) => value === dash)?.[1] ?? dash] as const);

/**
 * Border fields, as in PowerPoint: the color, width and dash of the line to draw, then buttons that draw it on edges of
 * the cells that formatting applies to. A button whose edges already have that line is pressed, and pressing it again
 * removes the line. The bubble shows the color as a swatch of its own, so it leaves the color field out.
 */
function tableBorderFields(
  fields: PropertyFields,
  canvas: SlideCanvas,
  table: TableElement,
  pen: TableBorderPen,
  withColor: boolean,
): void {
  const doc = fields.parent.ownerDocument;
  const range = canvas.tables.formatRange(table);
  const line = pen.line(table, range);
  let color: HTMLInputElement | undefined;
  if (withColor) {
    color = fields.input("borderColor", "罫線色", hexColor(canvas, line.color), "color");
    enableColorAlpha(color, line.color);
  }
  const width = fields.input("borderWidth", "罫線(pt)", line.width / EMU_PER_POINT, "number");
  width.min = "0.25";
  width.max = String(MAX_BORDER_POINTS);
  const dash = fields.select("borderDash", "罫線の線種", TABLE_DASHES, line.dash);
  dash.closest("label")!.classList.add("pg-field-wide");
  linePicker(dash, "dash");

  const cells = new Map(table.cells.map((cell) => [cell.id, cell]));
  const bordersOn = (target: TableBorderTarget) =>
    tableBorderSides(table, range, target).map(({ cellId, side }) => cells.get(cellId)!.borders[side]);
  const row = doc.createElement("div");
  row.className = "pg-field pg-field-wide pg-border-draw";
  const caption = doc.createElement("span");
  caption.textContent = "罫線の位置";
  const grid = doc.createElement("div");
  grid.className = "pg-border-targets";
  grid.setAttribute("role", "group");
  grid.setAttribute("aria-label", "罫線の位置");
  for (const { target, icon, label } of TABLE_BORDER_BUTTONS) {
    const button = doc.createElement("button");
    button.type = "button";
    button.title = label;
    button.setAttribute("aria-label", label);
    button.append(propertyIcon(doc, icon));
    if (target === "none") {
      // Pressed when the cells have no line at all.
      button.setAttribute("aria-pressed", String(bordersOn("all").every((border) => border.kind === "none")));
      button.onclick = () => canvas.tables.setBorders(table.id, "all", { kind: "none" });
    } else {
      const borders = bordersOn(target);
      const drawn = borders.length > 0 && borders.every((border) => sameJson(border, line));
      button.setAttribute("aria-pressed", String(drawn));
      button.disabled = !borders.length;
      button.onclick = () => {
        const own = currentTable(canvas, table.id);
        if (!own) return;
        const currentRange = canvas.tables.formatRange(own);
        const currentLine = pen.line(own, currentRange);
        const currentCells = new Map(own.cells.map((cell) => [cell.id, cell]));
        const currentBorders = tableBorderSides(own, currentRange, target).map(
          ({ cellId, side }) => currentCells.get(cellId)!.borders[side],
        );
        const currentDrawn = currentBorders.length > 0 && currentBorders.every((border) => sameJson(border, currentLine));
        canvas.tables.setBorders(table.id, target, currentDrawn ? { kind: "none" } : currentLine);
      };
    }
    grid.append(button);
  }
  row.append(caption, grid);
  fields.parent.append(row);

  // Changing the pen changes no border. The change event redraws the panel and the bubble with the new pen.
  fields.onChange((event) => {
    const own = currentTable(canvas, table.id);
    if (!own) return;
    const currentRange = canvas.tables.formatRange(own);
    const edit = color && colorEdit(event, color);
    if (edit && edit.kind !== "none") pen.change(own, currentRange, { color: applyColorEdit(pen.line(own, currentRange).color, edit) });
    else if (event.target === width) {
      // A width the document cannot store would make every button fail, so the pen keeps its width instead.
      const points = width.value.trim() ? propertyNumber(width) : Number.NaN;
      if (Number.isFinite(points) && points > 0 && points <= MAX_BORDER_POINTS)
        pen.change(own, currentRange, { width: Math.round(points * EMU_PER_POINT) });
    } else if (event.target === dash) pen.change(own, currentRange, { dash: dash.value as TableLine["dash"] });
  });
}

/** Fill of the selected cells and the border pen for the bubble. */
export function tableCellControls(canvas: SlideCanvas, table: TableElement, pen: TableBorderPen): TableCellControls {
  const initialRange = canvas.tables.formatRange(table);
  return {
    fill: shownFill(canvas, table),
    setFill: (edit) => canvas.tables.setCellStyle(table.id, (cell) => ({ fill: applyFillEdit(cell.fill, edit) })),
    borderColor: pen.line(table, initialRange).color,
    setBorderColor: (edit) => {
      const own = currentTable(canvas, table.id);
      if (!own || edit.kind === "none") return;
      const currentRange = canvas.tables.formatRange(own);
      pen.change(own, currentRange, { color: applyColorEdit(pen.line(own, currentRange).color, edit) });
    },
    borderOptions: (panel) => {
      const own = currentTable(canvas, table.id) ?? table;
      tableBorderFields(new PropertyFields(panel), canvas, own, pen, false);
    },
  };
}

/** 配置のタブ: 行と列。書式バブルを出さないときは、構造の操作もここに並べる。 */
export function tablePropertyFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, bubble: boolean): void {
  const focus = canvas.state.cells?.focus;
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
  const width = fields.input("columnWidth", "列幅(cm)", format.columnWidth / EMU_PER_CM, "number");
  const height = fields.input("rowHeight", "行高(cm)", format.rowHeight / EMU_PER_CM, "number");
  for (const input of [width, height]) {
    input.step = "0.1";
    input.min = "0.1";
  }
  fields.onChange(() =>
    canvas.editStructure(
      () => {
        const own = currentTable(canvas, table.id);
        if (!own?.cells.some((cell) => cell.id === format.cell.id)) return [];
        return setTableCellSize(own, format.cell.id, {
          ...(fields.dirty.has("columnWidth") && { width: Math.round(propertyNumber(width) * EMU_PER_CM) }),
          ...(fields.dirty.has("rowHeight") && { height: Math.round(propertyNumber(height) * EMU_PER_CM) }),
        });
      },
      { label: "セルの寸法変更" },
    ),
  );
}

/**
 * The operations on the structure of a table, for the format bubble, and for the panel when the host shows no bubble. Each
 * one applies to the selected cells where they are at that moment.
 */
export function tableActions(canvas: SlideCanvas, table: TableElement): BubbleAction[] {
  const { id } = table;
  const action = (label: string, icon: PropertyIconName, run: (table: TableElement) => Operation[], separate = false): BubbleAction => ({
    label,
    icon,
    separate,
    run: () => {
      if (canvas.state.busy) return;
      canvas.exitMode("text");
      const own = currentTable(canvas, id);
      if (!own) return;
      try {
        canvas.execute(run(own), label);
      } catch (error) {
        canvas.setStatus((error as Error).message, true);
      }
    },
  });
  const actions: BubbleAction[] = [
    action("内容に合わせて行高を調整", "fitRows", (own) => fitTableRows(canvas.editor.deck, id, canvas.tables.measure(own), "fit")),
    action("行高を均等に", "distributeRows", (own) => {
      const range = canvas.tables.formatRange(own);
      return distributeTableAxis(canvas.editor.deck, id, "row", range.row, range.rowSpan);
    }),
    action("列幅を均等に", "distributeColumns", (own) => {
      const range = canvas.tables.formatRange(own);
      return distributeTableAxis(canvas.editor.deck, id, "column", range.column, range.columnSpan);
    }),
  ];
  const focused = (own: TableElement) => own.cells.find((cell) => cell.id === canvas.state.cells?.focus);
  if (!canvas.tables.range(table) || !focused(table)) return actions;
  const onCell = (run: (cell: TableElement["cells"][number]) => Operation[]) => (own: TableElement) => {
    const cell = focused(own);
    return cell ? run(cell) : [];
  };
  actions.push(
    action(
      "セルを結合",
      "mergeCells",
      (own) => {
        const range = canvas.tables.range(own);
        return range ? mergeTableCells(canvas.editor.deck, id, range) : [];
      },
      true,
    ),
    action(
      "結合を解除",
      "splitCell",
      onCell((cell) => splitTableCell(canvas.editor.deck, id, cell.id)),
    ),
  );
  for (const [axis, label, size, before, after, remove] of [
    ["row", "行", "rowSpan", "rowAbove", "rowBelow", "deleteRow"],
    ["column", "列", "columnSpan", "columnLeft", "columnRight", "deleteColumn"],
  ] as const)
    actions.push(
      action(
        `${label}を前に追加`,
        before,
        onCell((cell) => changeTableAxis(canvas.editor.deck, id, axis, cell[axis], "insert")),
        true,
      ),
      action(
        `${label}を後に追加`,
        after,
        onCell((cell) => changeTableAxis(canvas.editor.deck, id, axis, cell[axis] + cell[size], "insert")),
      ),
      action(
        `${label}を削除`,
        remove,
        onCell((cell) => changeTableAxis(canvas.editor.deck, id, axis, cell[axis], "delete")),
      ),
    );
  return actions;
}
