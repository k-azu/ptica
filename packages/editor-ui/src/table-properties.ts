// Table formatting, the fill and borders of cells, and the size and structure of rows and columns. Used by the format
// panel and the format bubble.
import type { MenuItem, SlideCanvas } from "@ptica/canvas";
import {
  applyColorEdit,
  applyFillEdit,
  applyTablePreset,
  EMU_PER_POINT,
  type Fill,
  locateElement,
  type PaintEdit,
  sameJson,
  setTableCellSize,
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
import { attachPaint, colorEdit, type PaintSource } from "./color-field.ts";
import { convertFill } from "./fill-kinds.ts";
import { DEFAULT_SHAPE_FILL } from "./fill-properties.ts";
import { iconButton, type PropertyIconName } from "./icon-controls.ts";
import { dashPicture, LINE_DASHES, WIDTH_ITEMS } from "./line-properties.ts";
import { PropertyFields } from "./property-fields.ts";

/** The table as it is now. The one that a control was drawn from can be older. */
function currentTable(canvas: SlideCanvas, id: string): TableElement | undefined {
  const element = locateElement(canvas.editor.deck, id)?.element;
  return element?.type === "table" ? element : undefined;
}

/** Gives the whole table one of the looks that Ptica has. The table does not keep which one it was. */
export function tablePresetField(parent: HTMLElement, canvas: SlideCanvas, table: TableElement): void {
  const fields = new PropertyFields(parent);
  fields.select(
    "preset",
    "表の書式",
    [
      ["plain", "白地"],
      ["header", "見出し付き"],
      ["banded", "見出しと縞模様"],
    ],
    "",
    { caption: "書式", unlisted: "選んで付ける" },
  );
  fields.onChange(() =>
    canvas.editStructure(() => applyTablePreset(canvas.editor.deck, table.id, fields.value("preset") as "plain" | "header" | "banded"), {
      label: "表の書式",
    }),
  );
}

/** The fill of the selected cells, or of every cell when none are selected. */
export function cellFillField(parent: HTMLElement, canvas: SlideCanvas, table: TableElement): void {
  const fields = new PropertyFields(parent);
  const deck = themedDeck(canvas.editor.drawingDeck(), canvas.state.slideId);
  const fills = cellFills(canvas, table);
  const fill = fills[0]!;
  const input = fields.color("cellFill", "セルの塗りの色", fill.kind === "solid" ? fill.color : undefined, deck.theme, {
    caption: "塗り",
    mixed: fills.length > 1,
  });
  attachPaint(input, cellFillSource(canvas, table.id, fill));
  fields.onChange((event) => {
    const edit = colorEdit(event, input);
    if (edit) editCellFill(canvas, table.id, edit);
  });
}
/** What the color popover offers for the fill of cells, which PowerPoint fills with one color or none here. */
export const cellFillSource = (canvas: SlideCanvas, tableId: string, fill: Fill): PaintSource => ({
  kind: fill.kind,
  kinds: ["none", "solid"],
  choose: (kind) =>
    canvas.tables.setCellStyle(tableId, (cell) => ({
      fill: kind === "none" ? { kind } : cell.fill.kind === "none" ? DEFAULT_SHAPE_FILL : convertFill(cell.fill, kind),
    })),
});

/** Changes the fill of the selected cells, or of every cell when none are selected. */
export function editCellFill(canvas: SlideCanvas, tableId: string, edit: PaintEdit): void {
  canvas.tables.setCellStyle(tableId, (cell) => ({ fill: applyFillEdit(cell.fill, edit) }));
}

/** The fills of the cells that formatting applies to, each once. That of the focused or of the first cell comes first. */
export function cellFills(canvas: SlideCanvas, table: TableElement): Fill[] {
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
  return [...new Map([shown, ...cells.map((cell) => cell.fill)].map((fill) => [JSON.stringify(fill), fill])).values()];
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

const TABLE_DASHES = LINE_DASHES.filter(([dash]) => (TABLE_BORDER_DASHES as readonly string[]).includes(dash));

/**
 * Border fields, as in PowerPoint: the color, width and dash of the line to draw, then buttons that draw it on edges of
 * the cells that formatting applies to. A button whose edges already have that line is pressed, and pressing it again
 * removes the line. A change of the line to draw changes no border: penChanged runs after it, to show the new line.
 */
export function tableBorderFields(
  fields: PropertyFields,
  canvas: SlideCanvas,
  table: TableElement,
  pen: TableBorderPen,
  penChanged?: () => void,
): void {
  const doc = fields.parent.ownerDocument;
  const range = canvas.tables.formatRange(table);
  const line = pen.line(table, range);
  const { theme } = themedDeck(canvas.editor.drawingDeck(), canvas.state.slideId);
  const color = fields.color("borderColor", "罫線の色", line.color, theme, { caption: "色" });
  fields.row("太さ・種類", () => {
    fields.number("borderWidth", "罫線の太さ(pt)", line.width, { unit: "pt", min: 0.25, max: MAX_BORDER_POINTS, list: WIDTH_ITEMS });
    fields.select("borderDash", "罫線の種類", TABLE_DASHES, line.dash, { picture: dashPicture });
  });

  const cells = new Map(table.cells.map((cell) => [cell.id, cell]));
  const bordersOn = (target: TableBorderTarget) =>
    tableBorderSides(table, range, target).map(({ cellId, side }) => cells.get(cellId)!.borders[side]);
  const grid = doc.createElement("div");
  grid.className = "pg-border-targets";
  grid.setAttribute("role", "group");
  grid.setAttribute("aria-label", "罫線の位置");
  for (const { target, icon, label } of TABLE_BORDER_BUTTONS) {
    const button = iconButton(doc, label, icon);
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
  fields.row("位置", () => fields.append(grid));

  fields.onChange((event) => {
    const own = currentTable(canvas, table.id);
    if (!own) return;
    const currentRange = canvas.tables.formatRange(own);
    const edit = colorEdit(event, color);
    if (edit && edit.kind !== "none") pen.change(own, currentRange, { color: applyColorEdit(pen.line(own, currentRange).color, edit) });
    else if (fields.dirty.has("borderWidth")) pen.change(own, currentRange, { width: fields.stored("borderWidth") });
    else if (fields.dirty.has("borderDash")) pen.change(own, currentRange, { dash: fields.value("borderDash") as TableLine["dash"] });
    fields.dirty.clear();
    penChanged?.();
  });
}

/** The size of the selected cell. Where the host shows no bubble, the operations on the rows and the columns are here too. */
export function rowsAndColumnsFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, bubble: boolean): void {
  const fields = new PropertyFields(parent);
  if (!bubble) {
    const doc = parent.ownerDocument;
    const row = fields.row("", () => {
      for (const action of tableActions(canvas)) {
        if (!action) continue;
        const node = iconButton(doc, action.label, action.icon, action.run);
        node.disabled = action.disabled === true;
        if (action.reason) node.title += `（${action.reason}）`;
        fields.append(node);
      }
    });
    row.setAttribute("aria-label", "表の操作");
  }
  const focus = canvas.state.cells?.focus;
  const format = focus ? tableCellFormat(table, focus) : null;
  if (!format) return;
  fields.number("columnWidth", "列幅(cm)", format.columnWidth, { unit: "cm", min: 0.1, caption: "列の幅" });
  fields.number("rowHeight", "行高(cm)", format.rowHeight, { unit: "cm", min: 0.1, caption: "行の高さ" });
  fields.onChange(() =>
    canvas.editStructure(
      () => {
        const own = currentTable(canvas, table.id);
        if (!own?.cells.some((cell) => cell.id === format.cell.id)) return [];
        return setTableCellSize(own, format.cell.id, {
          ...(fields.dirty.has("columnWidth") && { width: fields.stored("columnWidth") }),
          ...(fields.dirty.has("rowHeight") && { height: fields.stored("rowHeight") }),
        });
      },
      { label: "セルの寸法変更" },
    ),
  );
}

/** The icons of the items of the menu of the canvas that change the rows, the columns and the cells of a table. */
const TABLE_ACTION_ICONS: Readonly<Record<string, PropertyIconName>> = {
  "fit-rows": "fitRows",
  "distribute-rows": "distributeRows",
  "distribute-columns": "distributeColumns",
  "merge-cells": "mergeCells",
  "split-cell": "splitCell",
  "row-before": "rowAbove",
  "row-after": "rowBelow",
  "delete-row": "deleteRow",
  "column-before": "columnLeft",
  "column-after": "columnRight",
  "delete-column": "deleteColumn",
};

/** An item of the menu of the canvas with an icon. Null separates the items around it. */
export type IconItem = MenuItem & { readonly icon: PropertyIconName };

/** The operations on the rows, the columns and the cells of the selected table, as its menu has them. */
export function tableActions(canvas: SlideCanvas): (IconItem | null)[] {
  const items = () => canvas.menu.items().find((item) => item?.id === "table")?.children ?? [];
  const actions = items().flatMap((item) => {
    const icon = item?.id && TABLE_ACTION_ICONS[item.id];
    // The table may have changed by the press, so the item of that moment runs.
    const run = () =>
      items()
        .find((one) => one?.id === item!.id)
        ?.run?.();
    return item ? (icon ? [{ ...item, icon, run }] : []) : [null];
  });
  return actions.filter((item, i) => item || (actions[i - 1] && actions[i + 1]));
}
