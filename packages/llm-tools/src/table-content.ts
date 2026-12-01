import {
  addTable,
  applyOperation,
  applyTablePreset,
  changeTableAxis,
  createTextRun,
  type Deck,
  type Frame,
  locateElement,
  type Operation,
  OperationError,
  points,
  resizeTable,
  setPlainText,
  tableCellAt,
} from "@ptica/core/engine";
import { Type } from "typebox";
import { ContentFont, contentFonts, textPlacement, textPlacementProps } from "./content-format.ts";
import type { Command } from "./definitions.ts";

const horizontalAlign = Type.Union([Type.Literal("left"), Type.Literal("center"), Type.Literal("right")]);
// Group the displayed digits without rounding fractional quantities or interpreting text identifiers.
const groupedNumber = new Intl.NumberFormat("en-US", { useGrouping: true, maximumSignificantDigits: 21 });

export const tableContentProperties = {
  rows: Type.Optional(Type.Integer({ minimum: 1, maximum: 100 })),
  columns: Type.Optional(Type.Integer({ minimum: 1, maximum: 100 })),
  values: Type.Optional(
    Type.Array(Type.Array(Type.Union([Type.String(), Type.Number(), Type.Null()]), { minItems: 1, maxItems: 100 }), {
      minItems: 1,
      maxItems: 100,
    }),
  ),
  columnWidths: Type.Optional(
    Type.Array(Type.Number({ minimum: 0.01, maximum: 100000 }), {
      minItems: 1,
      maxItems: 100,
      description: "Column widths in points. Supply one per column with a total equal to the table width.",
    }),
  ),
  preset: Type.Optional(Type.Union([Type.Literal("plain"), Type.Literal("header"), Type.Literal("banded")])),
  fontSize: Type.Optional(Type.Number({ minimum: 1, maximum: 4000, description: "Font size in points for all cells" })),
  fontFamily: Type.Optional(ContentFont),
  align: Type.Optional(horizontalAlign),
  columnStyles: Type.Optional(
    Type.Array(
      Type.Union([
        Type.Null(),
        Type.Object(
          {
            align: Type.Optional(horizontalAlign),
            groupThousands: Type.Optional(
              Type.Boolean({
                description: "Use comma grouping for numeric inputs. Strings are preserved verbatim. The result is editable cell text.",
              }),
            ),
          },
          { additionalProperties: false, minProperties: 1 },
        ),
      ]),
      {
        minItems: 1,
        maxItems: 100,
        description:
          "One entry per column, or null to inherit table formatting. Applies to data rows, excluding the first row of header and banded presets.",
      },
    ),
  ),
  ...textPlacement,
};

export function addTableContent(deck: Deck, edit: Extract<Command, { type: "addTable" }>, frame: Frame): Operation[] {
  const { values } = edit;
  const rows = edit.rows ?? values?.length;
  const columns = edit.columns ?? values?.[0]?.length;
  if (rows === undefined || columns === undefined)
    throw new OperationError("invalid-table", 'Supply values (e.g. [["Item", "Value"], ["Responses", 69]]) or rows and columns.');
  if (values && (values.length !== rows || values.some((row) => row.length !== columns)))
    throw new OperationError(
      "invalid-table",
      "Each row in values must have the same length. If supplied, rows and columns must match the array dimensions.",
    );
  if (edit.columnStyles && edit.columnStyles.length !== columns)
    throw new OperationError("invalid-table", `Supply one columnStyles entry per column (${columns}). Use null to inherit.`);
  const widths = edit.columnWidths?.map(points);
  if (widths && (widths.length !== columns || Math.abs(widths.reduce((a, b) => a + b, 0) - frame.cx) > columns))
    throw new OperationError("invalid-table", `Supply columnWidths for ${columns} columns totaling ${frame.cx / 12700} points.`);
  // ptからの丸めだけを末尾の列で吸収し、表の枠と列幅の合計を一致させる。
  if (widths) {
    widths[widths.length - 1]! += frame.cx - widths.reduce((a, b) => a + b, 0);
    if (widths.some((width) => width < 1)) throw new OperationError("invalid-table", "Column width must be greater than zero.");
  }
  const operations = addTable(deck, edit.slideId, edit.id, frame, rows, columns);
  let working = deck;
  for (const op of operations) working = applyOperation(working, op).deck;
  if (edit.preset) for (const op of applyTablePreset(working, edit.id, edit.preset)) working = applyOperation(working, op).deck;
  const table = locateElement(working, edit.id)!.element;
  if (table.type !== "table") throw new OperationError("invalid-target", "Inserted table not found.");
  const element = {
    ...table,
    columns: table.columns.map((column, i) => ({ ...column, width: widths?.[i] ?? column.width })),
    cells: table.cells.map((cell) => {
      const original = cell.text.paragraphs[0]!;
      const style = {
        ...original.endStyle,
        ...(edit.fontSize !== undefined ? { size: Math.round(edit.fontSize * 100) } : {}),
        ...(edit.fontFamily !== undefined ? { fonts: contentFonts(edit.fontFamily) } : {}),
      };
      const value = values?.[cell.row]?.[cell.column];
      const header = cell.row === 0 && (edit.preset === "header" || edit.preset === "banded");
      const column = header ? undefined : edit.columnStyles?.[cell.column];
      const align = column?.align ?? edit.align;
      const display = typeof value === "number" && column?.groupThousands ? groupedNumber.format(value) : String(value ?? "");
      const lines = display.replace(/\r\n?/gu, "\n").split("\n");
      return {
        ...cell,
        text: {
          ...cell.text,
          ...textPlacementProps(edit, cell.text.insets),
          paragraphs: lines.map((line) => ({
            ...original,
            inlines: line ? [createTextRun(line, style)] : [],
            endStyle: style,
            ...(align !== undefined ? { align } : {}),
          })),
        },
      };
    }),
  };
  return operations.map((op) => (op.type === "insertElement" ? { ...op, element } : op));
}

export function insertTableColumn(deck: Deck, edit: Extract<Command, { type: "insertTableColumn" }>): Operation[] {
  const { elementId, values = [], preserveWidth = true } = edit;
  const table = locateElement(deck, elementId)?.element;
  if (table?.type !== "table") throw new OperationError("invalid-target", "Target table not found.");
  const { index = table.columns.length } = edit;
  let width = edit.width === undefined ? undefined : points(edit.width);

  const operations: Operation[] = [];
  if (preserveWidth) {
    width ??= Math.max(1, Math.floor(table.frame.cx / (table.columns.length + 1)));
    const remaining = table.frame.cx - width;
    if (remaining < table.columns.length)
      throw new OperationError("invalid-size", "Cannot preserve total width. Reduce width or set preserveWidth to false.");
    for (const op of resizeTable(deck, elementId, { ...table.frame, cx: remaining })) {
      deck = applyOperation(deck, op).deck;
      operations.push(op);
    }
  }
  return [...operations, ...insertAxisWithValues(deck, elementId, "column", index, width, values)];
}

export function insertTableRow(deck: Deck, edit: Extract<Command, { type: "insertTableRow" }>): Operation[] {
  const { elementId, values = [], height } = edit;
  const table = locateElement(deck, elementId)?.element;
  if (table?.type !== "table") throw new OperationError("invalid-target", "Target table not found.");
  return insertAxisWithValues(
    deck,
    elementId,
    "row",
    edit.index ?? table.rows.length,
    height === undefined ? undefined : points(height),
    values,
  );
}

function insertAxisWithValues(
  deck: Deck,
  elementId: string,
  axis: "row" | "column",
  index: number,
  size: number | undefined,
  values: (string | number | null)[],
): Operation[] {
  const operations = changeTableAxis(deck, elementId, axis, index, "insert", size);
  for (const op of operations) {
    deck = applyOperation(deck, op).deck;
  }
  const expanded = locateElement(deck, elementId)?.element;
  if (expanded?.type !== "table") throw new OperationError("invalid-target", "Target table not found.");
  const other = axis === "row" ? expanded.columns : expanded.rows;
  const unit = axis === "row" ? "column" : "row";
  if (values.length > other.length) throw new OperationError("invalid-range", `Too many values for the number of ${unit}s in the table.`);
  for (const [i, value] of values.entries()) {
    if (value === null || value === "") continue;
    const cell = axis === "row" ? tableCellAt(expanded, index, i) : tableCellAt(expanded, i, index);
    if (!cell || (axis === "row" ? cell.rowSpan : cell.columnSpan) !== 1)
      throw new OperationError(
        "invalid-range",
        `The insertion position in ${unit} ${i + 1} falls inside a merged cell. Set this value to null.`,
      );
    operations.push(...setPlainText(deck, elementId, String(value), cell.id));
  }
  return operations;
}
