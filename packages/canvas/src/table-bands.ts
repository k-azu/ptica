// The bands above the columns and left of the rows of a selected table, which select them, and the signs between the
// bands, which add one there. canvas.css puts them outside the table and keeps their size on the screen.
import { type TableElement, type TableRange, tableCellAt } from "@ptica/core/app-api";
import type { CellRange } from "./canvas-state.ts";

export type TableAxis = "row" | "column";
export interface BandLabels {
  /** The name of the band of the row or the column at index, also its tooltip. */
  tableBand(axis: TableAxis, index: number): string;
  /** The name of a sign that adds a row or a column, also its tooltip. */
  addToTable(axis: TableAxis): string;
}

interface Mark {
  readonly tableId: string;
  readonly axis: TableAxis;
  readonly index: number;
}
const marks = new WeakMap<Element, Mark>();
const markAt = (target: EventTarget | null, selector: string): Mark | undefined => {
  const node = (target as Element | null)?.closest?.(selector);
  return node ? marks.get(node) : undefined;
};
/** The row or the column of the band that a press is on. */
export const tableBandAt = (target: EventTarget | null): Mark | undefined => markAt(target, ".pg-table-band");
/** Where the sign that a press is on adds a row or a column: before the one at index. */
export const tableAddAt = (target: EventTarget | null): Mark | undefined => markAt(target, ".pg-table-add");

const sizes = (table: TableElement, axis: TableAxis): number[] =>
  axis === "row" ? table.rows.map(({ height }) => height) : table.columns.map(({ width }) => width);

/** The rows or the columns from one to another, as the range of cells that covers them. */
export function bandCells(table: TableElement, axis: TableAxis, from: number, to: number): CellRange {
  const cell = (index: number, end: boolean) =>
    (axis === "row"
      ? tableCellAt(table, index, end ? table.columns.length - 1 : 0)
      : tableCellAt(table, end ? table.rows.length - 1 : 0, index))!.id;
  return { tableId: table.id, anchor: cell(from, false), focus: cell(to, true) };
}

/** The row or the column that a point is at, or the nearest one. The table and the point are on the slide, in EMU. */
export function bandIndexAt(table: TableElement, axis: TableAxis, point: { x: number; y: number }): number {
  let rest = axis === "row" ? point.y - table.frame.y : point.x - table.frame.x;
  const all = sizes(table, axis);
  const index = all.findIndex((size) => {
    rest -= size;
    return rest < 0;
  });
  return index < 0 ? all.length - 1 : index;
}

/** Whether a range of cells covers the whole row or column at index. */
export function coversBand(table: TableElement, range: TableRange | undefined, axis: TableAxis, index: number): boolean {
  if (!range) return false;
  return axis === "row"
    ? range.columnSpan === table.columns.length && index >= range.row && index < range.row + range.rowSpan
    : range.rowSpan === table.rows.length && index >= range.column && index < range.column + range.columnSpan;
}

/** The bands and the signs of a table on the slide. range is the selected cells, and scale is EMU per CSS px. */
export function tableBands(
  doc: Document,
  table: TableElement,
  { range, scale, labels }: { range: TableRange | undefined; scale: number; labels: BandLabels },
): HTMLElement {
  const host = doc.createElement("div");
  host.className = "pg-table-bands";
  const { x, y, cx, cy } = table.frame;
  Object.assign(host.style, { left: `${x / scale}px`, top: `${y / scale}px` });
  host.style.setProperty("--width", `${cx / scale}px`);
  host.style.setProperty("--height", `${cy / scale}px`);
  const add = (className: string, mark: Mark, name: string, place: Readonly<Record<string, number>>) => {
    const button = doc.createElement("button");
    button.type = "button";
    button.tabIndex = -1;
    button.className = className;
    button.dataset.axis = mark.axis;
    button.dataset.index = String(mark.index);
    button.title = name;
    button.setAttribute("aria-label", name);
    for (const [key, value] of Object.entries(place)) button.style.setProperty(`--${key}`, `${value / scale}px`);
    marks.set(button, mark);
    host.append(button);
    return button;
  };
  for (const axis of ["column", "row"] as const) {
    const all = sizes(table, axis);
    const starts = [0];
    for (const size of all) starts.push(starts.at(-1)! + size);
    for (const [index, size] of all.entries()) {
      const band = add("pg-table-band", { tableId: table.id, axis, index }, labels.tableBand(axis, index), { at: starts[index]!, size });
      band.toggleAttribute("data-selected", coversBand(table, range, axis, index));
    }
    for (const [index, at] of starts.entries()) {
      // Half of a thin row or column stays for the press that selects it.
      const room = Math.min(all[index - 1] ?? Infinity, all[index] ?? Infinity) / 4;
      const sign = add("pg-table-add", { tableId: table.id, axis, index }, labels.addToTable(axis), { at, room });
      sign.append(doc.createElement("span"));
    }
  }
  return host;
}
