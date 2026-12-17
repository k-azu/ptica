import type { Frame, Line, TableBorder, TableCell, TableElement, TextBody } from "@ptica/core/engine";
import { PptxImportError } from "./diagnostics.ts";
import { a, bool, nodes, number, textOf } from "./helpers.ts";
import type { Styles } from "./styles.ts";
import { tableStyle } from "./table-style.ts";
import { readText, readTextVertical } from "./text.ts";
import { NS, type XmlNode } from "./xml.ts";

type Grid = Pick<TableElement, "columns" | "rows" | "cells">;

export function readTable(
  table: XmlNode,
  frame: Frame,
  original: Frame,
  id: string,
  styles: Styles,
  part: string,
  consumeCells: (count: number) => void,
  consumeText: (text: TextBody) => void,
): Grid | undefined {
  const children = (node: XmlNode | undefined, name: string) => nodes(node).filter((n) => n.namespace === NS.drawing && n.name === name);
  function invalid(message: string): never {
    throw new PptxImportError("invalid-table", message, part);
  }
  const positive = (value: string | undefined) => {
    const n = number(value, 0, part);
    return n > 0 ? n : invalid("Table dimensions and merge spans must be positive integers.");
  };
  const columns = children(a(table, "tblGrid"), "gridCol"),
    rows = children(table, "tr");
  if (!columns.length || !rows.length) invalid("The table has no rows or columns.");
  consumeCells(columns.length * rows.length);
  if (columns.length > 100 || rows.length > 100 || frame.rot || frame.flipH || frame.flipV || frame.cx <= 0 || frame.cy < 0)
    return undefined;
  const widths = columns.map((c) => number(c.attributes.w, 0, part)),
    heights = rows.map((r) => number(r.attributes.h, 0, part));
  if (widths.some((n) => n <= 0) || heights.some((n) => n < 0)) return undefined;
  const fit = (values: number[], extent: number): number[] => {
    const total = values.reduce((sum, n) => sum + n, 0);
    if (!Number.isSafeInteger(total)) invalid("The total table size is too large.");
    if (total === 0) return values.map(() => 0);
    let sum = 0,
      previous = 0;
    return values.map((n) => {
      sum += n;
      const end = Math.round((sum / total) * extent),
        size = end - previous;
      previous = end;
      return size;
    });
  };
  const columnWidths = fit(widths, frame.cx),
    rowHeights = fit(heights, Math.round(heights.reduce((sum, height) => sum + height, 0) * (original.cy ? frame.cy / original.cy : 1)));
  if (columnWidths.some((n) => !Number.isSafeInteger(n) || n <= 0) || rowHeights.some((n) => !Number.isSafeInteger(n) || n < 0))
    return undefined;
  if (widths.reduce((s, n) => s + n, 0) !== original.cx)
    styles.warn("table-size-normalized", "Scaled the table columns to the saved outer frame.");
  // PowerPointは本文に合わせて必要な行だけ広げる。外枠への比例配分では隣の行まで変わる。
  if (heights.reduce((s, n) => s + n, 0) !== original.cy)
    styles.warn(
      "table-row-height-pending",
      "Kept the saved row heights as minimums. Call prepareImportedTables to settle the heights the text needs.",
    );
  const properties = a(table, "tblPr");
  const resolveStyle = tableStyle(properties, styles, rows.length, columns.length);
  if (bool(properties?.attributes.rtl))
    styles.warn("unsupported-table-direction", "Imported a right-to-left table with a left-to-right layout.");
  const fill = styles.fill(properties);
  const border = (node: XmlNode | undefined, fallback?: Line): TableBorder => {
    const line = styles.line(node, fallback);
    if (line.kind === "none") return line;
    const dash = line.dash === "dash" || line.dash === "sysDot" ? line.dash : "solid";
    if (
      dash !== line.dash ||
      line.headEnd.type !== "none" ||
      line.tailEnd.type !== "none" ||
      (node?.attributes.cmpd && node.attributes.cmpd !== "sng") ||
      a(node, "custDash")
    )
      styles.warn("unsupported-table-border", "Simplified unsupported cell borders.");
    return { kind: "solid", color: line.color, width: line.width, dash };
  };
  const cellProperties: (string | undefined)[] = [];
  const cells: TableCell[] = [],
    owners = new Int32Array(columns.length * rows.length).fill(-1);
  for (const [row, sourceRow] of rows.entries()) {
    const sourceCells = children(sourceRow, "tc");
    if (sourceCells.length !== columns.length) invalid("The number of cells in a table row does not match the number of columns.");
    for (const [column, source] of sourceCells.entries()) {
      const rowSpan = positive(source.attributes.rowSpan ?? "1"),
        columnSpan = positive(source.attributes.gridSpan ?? "1");
      if (row + rowSpan > rows.length || column + columnSpan > columns.length) invalid("A merged cell extends outside the table.");
      const hMerge = bool(source.attributes.hMerge),
        vMerge = bool(source.attributes.vMerge);
      const owner = owners[row * columns.length + column]!;
      if (hMerge || vMerge) {
        const anchor = cells[owner];
        if (!anchor || hMerge !== column > anchor.column || vMerge !== row > anchor.row) invalid("Invalid merge continuation flags.");
        if (row + rowSpan > anchor.row + anchor.rowSpan || column + columnSpan > anchor.column + anchor.columnSpan)
          invalid("The continuation range of a merged cell does not match its first cell.");
        if (textOf(a(source, "txBody")).trim()) invalid("A merged continuation cell contains text.");
        if (JSON.stringify(a(source, "tcPr")) !== cellProperties[owner])
          styles.warn(
            "unsupported-merged-cell-style",
            "Approximated the formatting of merged continuation cells with the formatting of the first cell.",
          );
        continue;
      }
      for (let r = row; r < row + rowSpan; r++)
        for (let c = column; c < column + columnSpan; c++) {
          const position = r * columns.length + c;
          if (owners[position] !== -1) invalid("Merged cells overlap.");
          owners[position] = cells.length;
        }
      const body = a(source, "txBody");
      if (!body) invalid("A table cell has no text body.");
      const inherited = resolveStyle?.(row, column, rowSpan, columnSpan);
      const text = readText(body, [source], styles, part, inherited?.text),
        props = a(source, "tcPr");
      for (const [key, attr, fallback] of [
        ["left", "marL", 91440],
        ["right", "marR", 91440],
        ["top", "marT", 45720],
        ["bottom", "marB", 45720],
      ] as const)
        text.insets[key] = Math.max(0, Math.min(51206400, number(props?.attributes[attr], fallback, part)));
      const anchor = props?.attributes.anchor ?? "t";
      text.anchor = anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top";
      if (props?.attributes.vert !== undefined) text.vertical = readTextVertical(props.attributes.vert, styles) ?? "horz";
      if (!["t", "ctr", "b"].includes(anchor) || bool(props?.attributes.anchorCtr))
        styles.warn("unsupported-table-text-layout", "Distributed cell alignment is not supported.");
      if (a(props, "lnTlToBr") || a(props, "lnBlToTr")) styles.warn("unsupported-table-border", "Diagonal cell borders are not supported.");
      consumeText(text);
      cellProperties.push(rowSpan > 1 || columnSpan > 1 ? JSON.stringify(props) : undefined);
      cells.push({
        id: `${id}-r${row}c${column}`,
        row,
        column,
        rowSpan,
        columnSpan,
        text,
        fill: styles.fill(props, inherited?.fill ?? fill, undefined, undefined, part),
        borders: {
          left: border(a(props, "lnL"), inherited?.borders.left),
          top: border(a(props, "lnT"), inherited?.borders.top),
          right: border(a(props, "lnR"), inherited?.borders.right),
          bottom: border(a(props, "lnB"), inherited?.borders.bottom),
        },
      });
    }
  }
  return {
    columns: columnWidths.map((width, i) => ({ id: `${id}-col${i}`, width })),
    rows: rowHeights.map((height, i) => ({ id: `${id}-row${i}`, height })),
    cells,
  };
}
