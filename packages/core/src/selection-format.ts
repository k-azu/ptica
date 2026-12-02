// 選択に対する書式の判断と変更。画面に依存しないので、どのUIからも同じ結果を得られる。
// 文言は持たない。何を表示するかの判断と、変更をOperationへ変える処理だけを置く。
import { getTextBody, locateElement, OperationError } from "./apply.ts";
import { applyColorEdit, type ColorEdit } from "./color.ts";
import { moveBy } from "./commands.ts";
import type { Operation, SettableElementProps } from "./drawing-operations.ts";
import type {
  Color,
  Deck,
  Fill,
  Frame,
  ImageElement,
  Line,
  Paragraph,
  ShapeElement,
  SlideElement,
  TableBorder,
  TableCell,
  TableElement,
  TextBody,
  TextStyle,
  Theme,
} from "./drawing-view.ts";
import { supportsTransform } from "./element-traits.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { sameJson } from "./snapshot.ts";
import { resizeTable, type TableRange } from "./table.ts";
import { resolvePosition, styleAt } from "./text.ts";
import type { TextTarget } from "./text-format.ts";

/** 複数の要素に共通の値。揃っていないときはmixedがtrueで、valueは先頭の要素の値。 */
export interface FormatValue<T> {
  value: T;
  mixed: boolean;
}

export interface SelectionFormat {
  /** 選択の順の要素。文書にないIDは除く。 */
  elements: SlideElement[];
  /** 共通の塗り。線以外の図形だけを選んでいるときに設定できる。 */
  fill: FormatValue<Fill> | null;
  /** 共通の線。図形と画像だけを選んでいるときに設定できる。 */
  line: FormatValue<Line> | null;
}

export interface FrameCapabilities {
  /** 始点と終点で指定する線か。 */
  line: boolean;
  /** 幅と高さを変えられるか。グループは子の変形で決まる。 */
  resize: boolean;
  /** 回転・反転できるか。表とグラフはPowerPointでもできない。 */
  rotate: boolean;
}

export interface TextFormat {
  /** 先頭の範囲の文字の書式。 */
  style: TextStyle;
  /** 先頭の範囲の段落。 */
  paragraph: Paragraph;
  /** 先頭の範囲の本文。 */
  body: TextBody;
  /** 範囲の間で揃っていない項目。 */
  mixed: Set<MixedTextKey>;
}

export type MixedTextKey = "size" | "color" | "bold" | "italic" | "underlineOn" | "strike" | "caps";

const hasFill = (el: SlideElement): el is ShapeElement => el.type === "shape" && !isLineGeometry(el.geometry);
const hasLine = (el: SlideElement): el is ShapeElement | ImageElement => el.type === "shape" || el.type === "image";

function common<T>(values: T[]): FormatValue<T> {
  return { value: values[0]!, mixed: new Set(values.map((value) => JSON.stringify(value))).size > 1 };
}

function selected(deck: Deck, ids: readonly string[]): SlideElement[] {
  return ids.flatMap((id) => {
    const element = locateElement(deck, id)?.element;
    return element ? [element] : [];
  });
}

/** 選択した要素で設定できる書式と、その現在の値。 */
export function selectionFormat(deck: Deck, ids: readonly string[]): SelectionFormat {
  const elements = selected(deck, ids);
  return {
    elements,
    fill: elements.length && elements.every(hasFill) ? common(elements.map((el) => el.fill)) : null,
    line: elements.length && elements.every(hasLine) ? common(elements.map((el) => el.line)) : null,
  };
}

export function frameCapabilities(el: SlideElement): FrameCapabilities {
  return {
    line: el.type === "shape" && isLineGeometry(el.geometry),
    resize: el.type !== "group",
    rotate: supportsTransform(el),
  };
}

function setProps(elements: SlideElement[], props: SettableElementProps): Operation[] {
  return elements.map((el) => ({ type: "setElementProps", elementId: el.id, props }));
}

/** 選択のうち塗りを持つ要素へ設定する。 */
export function setSelectionFill(deck: Deck, ids: readonly string[], fill: Fill): Operation[] {
  return setProps(selected(deck, ids).filter(hasFill), { fill });
}

/** 選択のうち線を持つ要素へ設定する。 */
export function setSelectionLine(deck: Deck, ids: readonly string[], line: Line): Operation[] {
  return setProps(selected(deck, ids).filter(hasLine), { line });
}

/** 色の部分変更、または塗り・線の削除。 */
export type PaintEdit = ColorEdit | { kind: "none" };

/** 不透明度だけの変更では単色以外を変えない。色の選択は単色へ切り替える。 */
export function applyFillEdit(fill: Fill, edit: PaintEdit): Fill {
  if (edit.kind === "none") return { kind: "none" };
  if (edit.kind === "alpha") return withSolidAlpha(fill, edit.alpha);
  return { kind: "solid", color: fill.kind === "solid" ? applyColorEdit(fill.color, edit) : edit.color };
}

/** 線の色・不透明度だけを変更する。線なしへの不透明度変更は何もしない。 */
export function applyLineEdit(line: Line, edit: PaintEdit): Line {
  if (edit.kind === "none") return { kind: "none" };
  if (edit.kind === "alpha") return withSolidAlpha(line, edit.alpha);
  return { ...solidLine(line), color: line.kind === "solid" ? applyColorEdit(line.color, edit) : edit.color };
}

export function setSelectionFillEdit(deck: Deck, ids: readonly string[], edit: PaintEdit): Operation[] {
  return selected(deck, ids)
    .filter(hasFill)
    .flatMap((el) => {
      const fill = applyFillEdit(el.fill, edit);
      return fill === el.fill ? [] : setProps([el], { fill });
    });
}

export function setSelectionLineEdit(deck: Deck, ids: readonly string[], edit: PaintEdit): Operation[] {
  return selected(deck, ids)
    .filter(hasLine)
    .flatMap((el) => {
      const line = applyLineEdit(el.line, edit);
      return line === el.line ? [] : setProps([el], { line });
    });
}

/** 単色の塗り・線の不透明度だけを変える。単色でなければそのまま返す。 */
export function withSolidAlpha<T extends Fill | Line | TableBorder>(paint: T, alpha: number): T {
  return paint.kind === "solid" ? { ...paint, color: applyColorEdit(paint.color, { kind: "alpha", alpha }) } : paint;
}

/** 選択の単色の塗りの不透明度だけを変える。色は要素ごとに保ち、単色でない塗りは変えない。 */
export function setSelectionFillAlpha(deck: Deck, ids: readonly string[], alpha: number): Operation[] {
  return setSelectionFillEdit(deck, ids, { kind: "alpha", alpha });
}

/** 選択の線の不透明度だけを変える。色・太さ・線種は要素ごとに保ち、線がなければ変えない。 */
export function setSelectionLineAlpha(deck: Deck, ids: readonly string[], alpha: number): Operation[] {
  return setSelectionLineEdit(deck, ids, { kind: "alpha", alpha });
}

/** 選択の塗りを同じ色の単色にする。すでに単色の要素は、それぞれの不透明度を保つ。 */
export function setSelectionFillColor(deck: Deck, ids: readonly string[], color: Color): Operation[] {
  return setSelectionFillEdit(deck, ids, { kind: "color", color });
}

/** 変更した項目だけを選択の線に重ねる。指定しなかった項目と不透明度は要素ごとに保ち、線がなければ既定の線を付ける。 */
export function setSelectionLinePatch(deck: Deck, ids: readonly string[], patch: LinePatch): Operation[] {
  return selected(deck, ids)
    .filter(hasLine)
    .flatMap((el) => {
      const { color, ...rest } = patch;
      const line = color ? applyLineEdit(el.line, { kind: "color", color }) : el.line;
      return setProps([el], { line: patchLine(line, rest) });
    });
}

/** セルの四辺の罫線の不透明度だけを変える。辺ごとの色・太さは保つ。 */
export function cellBordersWithAlpha(borders: TableCell["borders"], alpha: number): TableCell["borders"] {
  return patchCellBorders(borders, { paint: { kind: "alpha", alpha } });
}

export type TableBorderDash = Extract<TableBorder, { kind: "solid" }>["dash"];

/** A partial change to cell borders. Each side keeps the items the patch leaves out. */
export interface CellBorderPatch {
  width?: number;
  paint?: PaintEdit;
  dash?: TableBorderDash;
}

/** Zero width and a none paint remove the line. A side without a line gets one only for a color, a dash or a positive width. */
function patchTableBorder(side: TableBorder, patch: CellBorderPatch, fallback: Color): TableBorder {
  if (patch.width === 0 || patch.paint?.kind === "none") return { kind: "none" };
  if (side.kind === "none" && patch.width === undefined && patch.dash === undefined && patch.paint?.kind !== "color") return side;
  const base = side.kind === "solid" ? side : { kind: "solid" as const, color: fallback, width: 12700, dash: "solid" as const };
  return {
    ...base,
    ...(patch.width !== undefined ? { width: patch.width } : {}),
    ...(patch.dash !== undefined ? { dash: patch.dash } : {}),
    color: patch.paint ? applyColorEdit(base.color, patch.paint) : base.color,
  };
}

/** Applies a patch to all four sides of a cell. See patchTableBorder for when a side gains or loses its line. */
export function patchCellBorders(
  borders: TableCell["borders"],
  patch: CellBorderPatch,
  fallback: Color = { kind: "rgb", value: "000000" },
): TableCell["borders"] {
  const apply = (side: TableBorder) => patchTableBorder(side, patch, fallback);
  return { left: apply(borders.left), top: apply(borders.top), right: apply(borders.right), bottom: apply(borders.bottom) };
}

/** Edges of a cell range that a border change applies to, as in PowerPoint's Borders menu. */
export type TableBorderTarget = "all" | "outside" | "inside" | "top" | "bottom" | "left" | "right" | "insideHorizontal" | "insideVertical";

type RangeEdge = "top" | "bottom" | "left" | "right" | "insideHorizontal" | "insideVertical";
const TARGET_EDGES: Record<TableBorderTarget, readonly RangeEdge[]> = {
  all: ["top", "bottom", "left", "right", "insideHorizontal", "insideVertical"],
  outside: ["top", "bottom", "left", "right"],
  inside: ["insideHorizontal", "insideVertical"],
  top: ["top"],
  bottom: ["bottom"],
  left: ["left"],
  right: ["right"],
  insideHorizontal: ["insideHorizontal"],
  insideVertical: ["insideVertical"],
};

export interface TableBorderSide {
  cellId: string;
  side: keyof TableCell["borders"];
}

/** The whole table as a cell range. */
export function wholeTableRange(table: TableElement): TableRange {
  return { row: 0, column: 0, rowSpan: table.rows.length, columnSpan: table.columns.length };
}

/**
 * The cell sides that lie on the chosen edges of a range. Both cells that meet at an edge store it and both are drawn,
 * so an outer edge also includes the facing side of the neighboring cell outside the range. A merged neighbor stores one
 * side for its whole width, which can extend past the range. It is included all the same, because leaving it out would
 * keep its line on the edge however the range changes. Past the range the change reaches only that one side, and the
 * cell across from it keeps its own line there.
 */
export function tableBorderSides(table: TableElement, range: TableRange, target: TableBorderTarget): TableBorderSide[] {
  const top = range.row,
    bottom = range.row + range.rowSpan,
    left = range.column,
    right = range.column + range.columnSpan;
  if (
    ![top, left, range.rowSpan, range.columnSpan].every(Number.isInteger) ||
    top < 0 ||
    left < 0 ||
    range.rowSpan < 1 ||
    range.columnSpan < 1 ||
    bottom > table.rows.length ||
    right > table.columns.length
  )
    throw new OperationError("invalid-range", "Border range outside the table.");
  const overlaps = (cell: TableCell) =>
    cell.row < bottom && cell.row + cell.rowSpan > top && cell.column < right && cell.column + cell.columnSpan > left;
  const inside = (cell: TableCell) =>
    cell.row >= top && cell.row + cell.rowSpan <= bottom && cell.column >= left && cell.column + cell.columnSpan <= right;
  if (table.cells.some((cell) => overlaps(cell) && !inside(cell)))
    throw new OperationError("invalid-range", "A border range cannot cover part of a merged cell.");
  const edges = new Set(TARGET_EDGES[target]);
  const horizontal = (y: number): RangeEdge | undefined =>
    y === top ? "top" : y === bottom ? "bottom" : y > top && y < bottom ? "insideHorizontal" : undefined;
  const vertical = (x: number): RangeEdge | undefined =>
    x === left ? "left" : x === right ? "right" : x > left && x < right ? "insideVertical" : undefined;
  const sides: TableBorderSide[] = [];
  for (const cell of table.cells) {
    // Overlap is enough: a side within the range lies fully inside it, since the range never cuts a merged cell.
    const across = cell.column < right && cell.column + cell.columnSpan > left;
    const down = cell.row < bottom && cell.row + cell.rowSpan > top;
    const candidates = [
      ["top", across ? horizontal(cell.row) : undefined],
      ["bottom", across ? horizontal(cell.row + cell.rowSpan) : undefined],
      ["left", down ? vertical(cell.column) : undefined],
      ["right", down ? vertical(cell.column + cell.columnSpan) : undefined],
    ] as const;
    for (const [side, edge] of candidates) if (edge && edges.has(edge)) sides.push({ cellId: cell.id, side });
  }
  return sides;
}

/** What the chosen edges of a range have in common. An item is mixed when the edges differ in it. */
export interface TableBorderFormat {
  /** The color of the first edge with a line, or null when no edge has one. */
  color: FormatValue<Color | null>;
  /** Width in EMU. An edge without a line counts as 0. */
  width: FormatValue<number>;
  /** The dash of the edges that have a line. */
  dash: FormatValue<TableBorderDash>;
}

/** The current borders on the chosen edges, or null when the range has no such edge, such as inside a single cell. */
export function tableBorderFormat(table: TableElement, range: TableRange, target: TableBorderTarget): TableBorderFormat | null {
  const cells = new Map(table.cells.map((cell) => [cell.id, cell]));
  const borders = tableBorderSides(table, range, target).map(({ cellId, side }) => cells.get(cellId)!.borders[side]);
  if (!borders.length) return null;
  const lines = borders.flatMap((border) => (border.kind === "solid" ? [border] : []));
  const shared = <T>(values: T[], fallback: T): FormatValue<T> => ({
    value: values[0] ?? fallback,
    mixed: values.some((value) => !sameJson(value, values[0])),
  });
  return {
    color: {
      value: lines[0]?.color ?? null,
      mixed: shared(
        borders.map((b) => (b.kind === "solid" ? b.color : null)),
        null,
      ).mixed,
    },
    width: shared(
      borders.map((b) => (b.kind === "solid" ? b.width : 0)),
      0,
    ),
    dash: shared(
      lines.map((line) => line.dash),
      "solid",
    ),
  };
}

/**
 * Changes the borders on the chosen edges of a range and keeps every other side. A new line takes the color of the
 * first line already on those edges, so that it matches the color the editor shows.
 */
export function setTableBorders(
  deck: Deck,
  tableId: string,
  range: TableRange,
  target: TableBorderTarget,
  patch: CellBorderPatch,
): Operation[] {
  const table = locateElement(deck, tableId)?.element;
  if (table?.type !== "table") throw new OperationError("invalid-target", `Table not found: ${tableId}`);
  const chosen = new Map<string, TableBorderSide["side"][]>();
  for (const { cellId, side } of tableBorderSides(table, range, target)) chosen.set(cellId, [...(chosen.get(cellId) ?? []), side]);
  const fallback = tableBorderFormat(table, range, target)?.color.value ?? { kind: "rgb", value: "000000" };
  let changed = false;
  const cells = table.cells.map((cell) => {
    const sides = chosen.get(cell.id);
    if (!sides) return cell;
    const borders = { ...cell.borders };
    for (const side of sides) borders[side] = patchTableBorder(cell.borders[side], patch, fallback);
    if (sameJson(borders, cell.borders)) return cell;
    changed = true;
    return { ...cell, borders };
  });
  return changed ? [{ type: "setElementProps", elementId: table.id, props: { cells } }] : [];
}

/** 要素の位置・寸法・回転を変える。指定しなかった項目は保つ。表は行列、グループは子も一緒に変わる。 */
export function setElementFrame(deck: Deck, id: string, patch: Partial<Frame>): Operation[] {
  const el = locateElement(deck, id)?.element;
  if (!el) throw new OperationError("not-found", `Element not found: ${id}`);
  const frame = { ...el.frame, ...patch };
  if (patch.rot !== undefined) frame.rot = ((patch.rot % 21600000) + 21600000) % 21600000;
  if (el.type === "table") return resizeTable(deck, el.id, frame);
  if (el.type !== "group") return setProps([el], { frame });
  const moved = moveBy(deck, [el.id], frame.x - el.frame.x, frame.y - el.frame.y);
  if (patch.rot === undefined && patch.flipH === undefined && patch.flipV === undefined) return moved;
  // 移動後の枠に回転・反転だけを重ねる。
  return [
    ...moved,
    ...setProps([el], { frame: { ...el.frame, x: frame.x, y: frame.y, rot: frame.rot, flipH: frame.flipH, flipV: frame.flipV } }),
  ];
}

/** 複数の範囲で値が揃っていない文字の書式。 */
export function mixedTextKeys(deck: Deck, targets: readonly TextTarget[]): Set<MixedTextKey> {
  const styles = targets.map((target) => styleAt(getTextBody(deck, target.elementId, target.cellId, target.textSlot), target.from ?? 0));
  const picks: Record<MixedTextKey, (style: TextStyle) => unknown> = {
    size: (s) => s.size,
    color: (s) => s.color,
    bold: (s) => s.bold,
    italic: (s) => s.italic,
    caps: (s) => s.caps ?? "none",
    underlineOn: (s) => s.underline !== "none",
    strike: (s) => s.strike,
  };
  const mixed = new Set<MixedTextKey>();
  for (const [key, pick] of Object.entries(picks) as [MixedTextKey, (style: TextStyle) => unknown][])
    if (new Set(styles.map((style) => JSON.stringify(pick(style)))).size > 1) mixed.add(key);
  return mixed;
}

/** 文字の書式の現在の値と混在。対象がなければnull。入力中の値はSlideCanvasのcurrentTextFormatで読む。 */
export function textFormat(deck: Deck, targets: readonly TextTarget[]): TextFormat | null {
  const first = targets[0];
  if (!first) return null;
  const body = getTextBody(deck, first.elementId, first.cellId, first.textSlot);
  const position = first.from ?? 0;
  return {
    style: styleAt(body, position),
    paragraph: body.paragraphs[resolvePosition(body, position).index]!,
    body,
    mixed: mixedTextKeys(deck, targets),
  };
}

/** 表示するフォント名。テーマのフォントは名前へ解決する。 */
export function textFontName(style: TextStyle, script: "latin" | "eastAsian", theme: Theme): string {
  const font = style.fonts[script];
  return font.kind === "name" ? font.value : theme.fonts[font.value][script];
}

/** 下線の有無を切り替える。付けるときは今の種類を保ち、なければ一重にする。 */
export function underlineFor(style: TextStyle, on: boolean): TextStyle["underline"] {
  if (!on) return "none";
  return style.underline === "none" ? "single" : style.underline;
}

export type SolidLine = Extract<Line, { kind: "solid" }>;

export interface LinePatch {
  color?: Color;
  width?: number;
  dash?: SolidLine["dash"];
  headEnd?: SolidLine["headEnd"]["type"];
  tailEnd?: SolidLine["tailEnd"]["type"];
}

/** 線の書式の土台。線がないときは、1ptの黒の実線から始める。 */
export function solidLine(line: Line): SolidLine {
  if (line.kind === "solid") return line;
  return {
    kind: "solid",
    color: { kind: "rgb", value: "000000" },
    width: 12700,
    dash: "solid",
    headEnd: { type: "none", width: "med", length: "med" },
    tailEnd: { type: "none", width: "med", length: "med" },
  };
}

/** 変更した項目だけを線に重ねる。線がなければ既定の線を付ける。 */
export function patchLine(line: Line, patch: LinePatch): SolidLine {
  const base = solidLine(line);
  return {
    ...base,
    ...(patch.color ? { color: patch.color } : {}),
    ...(patch.width !== undefined ? { width: patch.width } : {}),
    ...(patch.dash ? { dash: patch.dash } : {}),
    ...(patch.headEnd ? { headEnd: { ...base.headEnd, type: patch.headEnd } } : {}),
    ...(patch.tailEnd ? { tailEnd: { ...base.tailEnd, type: patch.tailEnd } } : {}),
  };
}

export interface TableCellFormat {
  cell: TableCell;
  columnWidth: number;
  rowHeight: number;
  /** 背景の色。単色でなければnull。 */
  fillColor: Color | null;
  /** 罫線の色。線がなければnull。左の罫線を代表にする。 */
  borderColor: Color | null;
  /** 罫線の太さ（EMU）。線がなければ0。 */
  borderWidth: number;
}

/** セルの現在の書式。セルがなければnull。 */
export function tableCellFormat(table: TableElement, cellId: string): TableCellFormat | null {
  const cell = table.cells.find((c) => c.id === cellId);
  if (!cell) return null;
  const border = cell.borders.left;
  return {
    cell,
    columnWidth: table.columns[cell.column]!.width,
    rowHeight: table.rows[cell.row]!.height,
    fillColor: cell.fill.kind === "solid" ? cell.fill.color : null,
    borderColor: border.kind === "solid" ? border.color : null,
    borderWidth: border.kind === "solid" ? border.width : 0,
  };
}

/** 四辺に同じ罫線を引く。太さが0なら罫線なし。 */
export function uniformCellBorders(color: Color, width: number): TableCell["borders"] {
  const line = width === 0 ? ({ kind: "none" } as const) : ({ kind: "solid", color, width, dash: "solid" } as const);
  return { left: line, right: line, top: line, bottom: line };
}

/** セルの列幅・行高を変える。表全体の枠も合わせる。指定しなかった方は保つ。 */
export function setTableCellSize(table: TableElement, cellId: string, size: { width?: number; height?: number }): Operation[] {
  const cell = table.cells.find((c) => c.id === cellId);
  if (!cell) throw new OperationError("not-found", "Cell not found.");
  const columns = table.columns.map((c, i) => (i === cell.column && size.width !== undefined ? { ...c, width: size.width } : c));
  const rows = table.rows.map((r, i) => (i === cell.row && size.height !== undefined ? { ...r, height: size.height } : r));
  const frame = {
    ...table.frame,
    cx: columns.reduce((sum, column) => sum + column.width, 0),
    cy: rows.reduce((sum, row) => sum + row.height, 0),
  };
  return setProps([table], { columns, rows, frame });
}
