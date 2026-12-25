// Table formatting, the fill and borders of cells, and the size and structure of rows and columns. Used by the format
// panel and the format bubble.
import type { MenuItem, SlideCanvas } from "@ptica/canvas";
import {
  applyColorEdit,
  applyFillEdit,
  applyTablePreset,
  EMU_PER_POINT,
  type Fill,
  hasTablePreset,
  locateElement,
  type PaintEdit,
  sameJson,
  setTableRangeSize,
  TABLE_BORDER_DASHES,
  type TableBorder,
  type TableBorderTarget,
  type TableElement,
  type TablePreset,
  type TableRange,
  tableBorderSides,
  tableCellAt,
  tablePresetFill,
  themedDeck,
  wholeTableRange,
} from "@ptica/core/engine";
import { attachPaint, colorEdit, type PaintSource } from "./color-field.ts";
import { convertFill } from "./fill-kinds.ts";
import { DEFAULT_SHAPE_FILL } from "./fill-properties.ts";
import { iconButton, type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { dashPicture, LINE_DASHES, WIDTH_ITEMS } from "./line-properties.ts";
import { PropertyFields } from "./property-fields.ts";

export const TABLE_LOOK = "表の見た目";

/** The table as it is now. The one that a control was drawn from can be older. */
function currentTable(canvas: SlideCanvas, id: string): TableElement | undefined {
  const element = locateElement(canvas.editor.deck, id)?.element;
  return element?.type === "table" ? element : undefined;
}

const PRESETS = [
  ["plain", "白地"],
  ["header", "見出し"],
  ["banded", "縞"],
] as const satisfies readonly (readonly [TablePreset, string])[];

/** A small table with the rows that the preset fills. */
function presetPicture(doc: Document, preset: TablePreset): SVGSVGElement {
  const strength = { accent1: "1", lt2: "0.45", lt1: undefined };
  const picture = propertyIcon(doc, "table");
  picture.prepend(
    ...[0, 1, 2].flatMap((row) => {
      const opacity = strength[tablePresetFill(preset, row)];
      if (!opacity) return [];
      const fill = doc.createElementNS(picture.namespaceURI as "http://www.w3.org/2000/svg", "path");
      fill.setAttribute("d", `M3 ${5 + row * 5}h18v${row === 2 ? 4 : 5}H3z`);
      fill.setAttribute("fill", "currentColor");
      fill.setAttribute("stroke", "none");
      fill.setAttribute("fill-opacity", opacity);
      return [fill];
    }),
  );
  return picture;
}
/** Gives the whole table one of the looks that Ptica has, and marks the one that its fills and borders are. */
export function tablePresetFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement): void {
  const fields = new PropertyFields(parent);
  const row = fields.row("", () => {
    for (const [preset, label] of PRESETS) {
      const button = fields.button(label, () =>
        canvas.editStructure(() => applyTablePreset(canvas.editor.deck, table.id, preset), { label: TABLE_LOOK }),
      );
      button.prepend(presetPicture(parent.ownerDocument, preset));
      button.setAttribute("aria-pressed", String(hasTablePreset(table, preset)));
    }
  });
  row.setAttribute("aria-label", TABLE_LOOK);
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
 * edges first, then single sides and なし, which removes every line like PowerPoint's No Border.
 */
const TABLE_BORDER_BUTTONS: readonly { target: TableBorderTarget | "none"; icon: PropertyIconName; label: string }[] = [
  { target: "all", icon: "borderAll", label: "格子" },
  { target: "outside", icon: "borderOutside", label: "外枠" },
  { target: "inside", icon: "borderInside", label: "内側" },
  { target: "insideHorizontal", icon: "borderInsideHorizontal", label: "内側の横" },
  { target: "insideVertical", icon: "borderInsideVertical", label: "内側の縦" },
  { target: "top", icon: "borderTop", label: "上" },
  { target: "bottom", icon: "borderBottom", label: "下" },
  { target: "left", icon: "borderLeft", label: "左" },
  { target: "right", icon: "borderRight", label: "右" },
  { target: "none", icon: "borderNone", label: "なし" },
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

/**
 * The size of the selected rows and columns, or of all of them when no cells are selected. Where the host shows no
 * bubble, the operations on the rows, the columns and the cells are here too.
 */
export function rowsAndColumnsFields(parent: HTMLElement, canvas: SlideCanvas, table: TableElement, bubble: boolean): void {
  const fields = new PropertyFields(parent);
  const doc = parent.ownerDocument;
  const actions = tableActions(canvas);
  const press = (node: HTMLButtonElement, { label, disabled, reason }: IconItem) => {
    node.disabled = disabled === true;
    node.setAttribute("aria-label", label);
    node.title = reason ? `${label}（${reason}）` : label;
  };
  if (!bubble) {
    const row = fields.row("", () => {
      for (const action of actions) {
        if (!action || SIZE_ACTIONS.has(action.id!)) continue;
        const node = iconButton(doc, action.label, action.icon, action.run);
        press(node, action);
        fields.append(node);
      }
    });
    if (!row.querySelector("button")) row.remove();
    row.setAttribute("aria-label", "表の操作");
  }
  const { row, rowSpan, column, columnSpan } = canvas.tables.formatRange(table);
  const size = (key: string, label: string, caption: string, sizes: readonly number[], evenOut: string) => {
    const action = actions.find((item) => item?.id === evenOut);
    fields.row(caption, () => {
      fields.number(key, label, sizes[0]!, { unit: "cm", min: 0.1, mixed: sizes.some((other) => other !== sizes[0]) });
      if (action) press(fields.button("均等に", action.run!), action);
    });
  };
  const widths = table.columns.slice(column, column + columnSpan).map(({ width }) => width);
  const heights = table.rows.slice(row, row + rowSpan).map(({ height }) => height);
  size("columnWidth", "列の幅(cm)", "列の幅", widths, "distribute-columns");
  size("rowHeight", "行の高さ(cm)", "行の高さ", heights, "distribute-rows");
  const fit = actions.find((item) => item?.id === "fit-rows");
  if (fit) press(fields.link(fit.label, fit.run!), fit);
  fields.onChange(() =>
    canvas.editStructure(
      () => {
        const own = currentTable(canvas, table.id);
        if (!own) return [];
        return setTableRangeSize(own, canvas.tables.formatRange(own), {
          ...(fields.dirty.has("columnWidth") && { width: fields.stored("columnWidth") }),
          ...(fields.dirty.has("rowHeight") && { height: fields.stored("rowHeight") }),
        });
      },
      { label: "セルの寸法変更" },
    ),
  );
}

/** The items of the menu of the canvas for the sizes of the rows and the columns, which have fields in the panel. */
const SIZE_ACTIONS: ReadonlySet<string> = new Set(["fit-rows", "distribute-rows", "distribute-columns"]);
/** The commands of the canvas that change the rows, the columns and the cells of a table, in groups, with their icons. */
const TABLE_ACTIONS: readonly Readonly<Record<string, PropertyIconName>>[] = [
  { "fit-rows": "fitRows", "distribute-rows": "distributeRows", "distribute-columns": "distributeColumns" },
  { "merge-cells": "mergeCells", "split-cell": "splitCell" },
  { "row-before": "rowAbove", "row-after": "rowBelow", "delete-row": "deleteRow" },
  { "column-before": "columnLeft", "column-after": "columnRight", "delete-column": "deleteColumn" },
];

/** An item of the menu of the canvas with an icon. Null separates the items around it. */
export type IconItem = MenuItem & { readonly icon: PropertyIconName };

/** The operations on the rows, the columns and the cells of the selected table. */
export function tableActions(canvas: SlideCanvas): (IconItem | null)[] {
  const commands = () => {
    const menu = canvas.menu.items().find((item) => item?.id === "table")?.children ?? [];
    return new Map([...menu, ...canvas.tables.axisCommands()].flatMap((item) => (item?.id ? [[item.id, item] as const] : [])));
  };
  const now = commands();
  const groups = TABLE_ACTIONS.map((group) =>
    Object.entries(group).flatMap(([id, icon]) => {
      const command = now.get(id);
      // The table may have changed by the press, so the command of that moment runs.
      return command ? [{ ...command, icon, run: () => commands().get(id)?.run?.() }] : [];
    }),
  ).filter((group) => group.length);
  return groups.flatMap((group, i) => (i ? [null, ...group] : group));
}
