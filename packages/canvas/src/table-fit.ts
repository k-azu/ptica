// The size of one row or column that holds the content of its cells, which a double click on its border gives it.
import {
  type Deck,
  isVerticalText,
  locateElement,
  type Operation,
  resizeTableAxis,
  slideSpace,
  type TableElement,
  themedDeck,
} from "@ptica/core/engine";
import { measureTextBody } from "@ptica/renderer/adapter";
import { measureTableCellHeights } from "@ptica/renderer/engine";

/** The text of a cell wraps a little before the edge of the cell, so its column is this much wider, in EMU. */
const WRAP_ROOM = 9525;

/**
 * Fits a row or a column to its content. A cell that is merged with others takes what they leave. A column stays as wide
 * as it is when it is empty, and does not grow out of the slide.
 */
export function fitTableAxis(
  doc: Document,
  deck: Deck,
  slideId: string,
  tableId: string,
  axis: "row" | "column",
  index: number,
): Operation[] {
  const table = locateElement(deck, tableId)?.element;
  if (table?.type !== "table") return [];
  const themed = themedDeck(deck, slideId);
  const cells = table.cells.filter((cell) =>
    axis === "row" ? covers(cell.row, cell.rowSpan, index) : covers(cell.column, cell.columnSpan, index),
  );
  const rows = table.rows.map(({ height }) => height),
    columns = table.columns.map(({ width }) => width);
  if (axis === "row") {
    const heights = measureTableCellHeights(themed, { ...table, cells }, { document: doc });
    const needs = cells.map((cell) => heights[cell.id]! - spanned(rows, cell.row, cell.rowSpan) + rows[index]!);
    return resizeTableAxis(deck, tableId, axis, index, Math.max(1, ...needs));
  }
  const needs = cells.flatMap((cell) => {
    if (cell.text.paragraphs.every(({ inlines }) => !inlines.some((inline) => inline.type !== "text" || inline.text))) return [];
    // Vertical text wraps at the height of its cell. Other text gets the width that it has on one line.
    const { width } = isVerticalText(cell.text)
      ? measureTextBody(themed, cell.text, spanned(rows, cell.row, cell.rowSpan), { document: doc })
      : measureTextBody(themed, { ...cell.text, wrap: false }, 0, { document: doc });
    return width + WRAP_ROOM - spanned(columns, cell.column, cell.columnSpan) + columns[index]!;
  });
  if (!needs.length) return [];
  const { frame } = locateElement(slideSpace(deck, [tableId]).deck, tableId)!.element as TableElement;
  const room = Math.max(columns[index]!, columns[index]! + deck.slideSize.cx - frame.x - frame.cx);
  return resizeTableAxis(deck, tableId, axis, index, Math.max(1, Math.min(room, Math.max(...needs))));
}

const covers = (start: number, span: number, index: number): boolean => start <= index && index < start + span;
const spanned = (sizes: readonly number[], start: number, span: number): number =>
  sizes.slice(start, start + span).reduce((sum, size) => sum + size, 0);
