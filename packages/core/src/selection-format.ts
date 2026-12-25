// 選択に対する書式の判断と変更。画面に依存しないので、どのUIからも同じ結果を得られる。
// 文言は持たない。何を表示するかの判断と、変更をOperationへ変える処理だけを置く。
import { applyOperation, getTextBody, locateElement, OperationError } from "./apply.ts";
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
import { contentFrame, normalizeAngle } from "./geometry.ts";
import { isLineGeometry } from "./preset-geometry.ts";
import { scaleElement } from "./selection-transform.ts";
import { sameJson } from "./snapshot.ts";
import { resizeTable, type TableRange } from "./table.ts";
import { inlineLength, paragraphLength, resolvePosition, styleAt, textLength } from "./text.ts";
import type { TextTarget } from "./text-format.ts";

/** 複数の要素に共通の値。揃っていないときはmixedがtrueで、valueは先頭の要素の値。 */
interface FormatValue<T> {
  value: T;
  mixed: boolean;
}

interface SelectionFormat {
  /** 選択の順の要素。文書にないIDは除く。 */
  elements: SlideElement[];
  /** 共通の塗り。線以外の図形だけを選んでいるときに設定できる。 */
  fill: FormatValue<Fill> | null;
  /** 共通の線。図形と画像だけを選んでいるときに設定できる。 */
  line: FormatValue<Line> | null;
}

interface FrameCapabilities {
  /** 始点と終点で指定する線か。 */
  line: boolean;
  /** Whether the width and the height keep their ratio, as those of a group do with all that is in it. */
  keepsRatio: boolean;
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

type MixedTextKey = keyof typeof STYLE_VALUES | keyof typeof PARAGRAPH_VALUES | keyof typeof BODY_VALUES;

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
    keepsRatio: el.type === "group",
    rotate: supportsTransform(el),
  };
}

function setProps(elements: SlideElement[], props: SettableElementProps): Operation[] {
  return elements.map((el) => ({ type: "setElementProps", elementId: el.id, props }));
}

/** Sets the fill of the selected elements that have one. */
export function setSelectionFill(deck: Deck, ids: readonly string[], fill: Fill): Operation[] {
  return setProps(selected(deck, ids).filter(hasFill), { fill });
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

/** 単色の塗り・線の不透明度だけを変える。単色でなければそのまま返す。 */
function withSolidAlpha<T extends Fill | Line | TableBorder>(paint: T, alpha: number): T {
  return paint.kind === "solid" ? { ...paint, color: applyColorEdit(paint.color, { kind: "alpha", alpha }) } : paint;
}

/** セル罫線の部分変更。省略した項目は辺ごとに保つ。 */
interface CellBorderPatch {
  width?: number;
  paint?: PaintEdit;
}

/** 太さ0と塗りなしは線を消す。線のない辺は色・正の太さを指定したときだけ作る。 */
export function patchCellBorders(
  borders: TableCell["borders"],
  patch: CellBorderPatch,
  fallback: Color = { kind: "rgb", value: "000000" },
): TableCell["borders"] {
  const apply = (side: TableBorder): TableBorder => {
    if (patch.width === 0 || patch.paint?.kind === "none") return { kind: "none" };
    if (side.kind === "none" && patch.width === undefined && patch.paint?.kind !== "color") return side;
    const base = side.kind === "solid" ? side : { kind: "solid" as const, color: fallback, width: 12700, dash: "solid" as const };
    return {
      ...base,
      ...(patch.width !== undefined ? { width: patch.width } : {}),
      color: patch.paint ? applyColorEdit(base.color, patch.paint) : base.color,
    };
  };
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

interface TableBorderSide {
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
  if (![top, left, range.rowSpan, range.columnSpan].every(Number.isInteger) || range.rowSpan < 1 || range.columnSpan < 1)
    throw new OperationError("invalid-range", "A border range needs integer positions and spans of at least 1.");
  if (top < 0 || left < 0 || bottom > table.rows.length || right > table.columns.length)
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

/** Sets every side on the chosen edges of a range to one border, a line or none, and keeps every other side. */
export function setTableBorders(
  deck: Deck,
  tableId: string,
  range: TableRange,
  target: TableBorderTarget,
  border: TableBorder,
): Operation[] {
  const table = locateElement(deck, tableId)?.element;
  if (table?.type !== "table") throw new OperationError("invalid-target", `Table not found: ${tableId}`);
  const chosen = new Map<string, TableBorderSide["side"][]>();
  for (const { cellId, side } of tableBorderSides(table, range, target)) chosen.set(cellId, [...(chosen.get(cellId) ?? []), side]);
  let changed = false;
  const cells = table.cells.map((cell) => {
    const sides = chosen.get(cell.id);
    if (!sides || sides.every((side) => sameJson(cell.borders[side], border))) return cell;
    changed = true;
    return { ...cell, borders: { ...cell.borders, ...Object.fromEntries(sides.map((side) => [side, border])) } };
  });
  return changed ? [{ type: "setElementProps", elementId: table.id, props: { cells } }] : [];
}

/**
 * Changes the place, the size and the rotation of an element, and keeps what the patch leaves out. A table changes its
 * rows and columns. For a group these are the values of its contentFrame, and its children come along. A group keeps its
 * ratio, so its height follows from the width, or the width from a height alone.
 */
export function setElementFrame(deck: Deck, id: string, patch: Partial<Frame>): Operation[] {
  const el = locateElement(deck, id)?.element;
  if (!el) throw new OperationError("not-found", `Element not found: ${id}`);
  const frame = { ...contentFrame(el), ...patch };
  if (patch.rot !== undefined) frame.rot = normalizeAngle(patch.rot);
  if (el.type === "table") return resizeTable(deck, el.id, frame);
  if (el.type !== "group") return setProps([el], { frame });
  const own = contentFrame(el);
  const side = (["cx", "cy"] as const).find((side) => patch[side] !== undefined && own[side] > 0);
  if (side) {
    // The place of the frame stays, whatever its rotation.
    const scaled = scaleElement(el, Math.max(1, patch[side]!) / own[side], own);
    const { cx: _cx, cy: _cy, ...rest } = patch;
    if (!Object.keys(rest).length) return scaled;
    const next = scaled.reduce((current, operation) => applyOperation(current, operation).deck, deck);
    return [...scaled, ...setElementFrame(next, id, rest)];
  }
  const { rot, flipH, flipV } = frame,
    turned = { ...el.frame, rot, flipH, flipV };
  // What the group shows turns and flips around its own center, wherever the frame of the group is.
  const from = contentFrame({ ...el, frame: turned }),
    dx = frame.x - from.x,
    dy = frame.y - from.y;
  const moved = moveBy(deck, [el.id], dx, dy);
  if (patch.rot === undefined && patch.flipH === undefined && patch.flipV === undefined) return moved;
  return [...moved, ...setProps([el], { frame: { ...turned, x: turned.x + dx, y: turned.y + dy } })];
}

const STYLE_VALUES = {
  latin: (s: TextStyle) => s.fonts.latin,
  eastAsian: (s: TextStyle) => s.fonts.eastAsian,
  size: (s: TextStyle) => s.size,
  color: (s: TextStyle) => s.color,
  bold: (s: TextStyle) => s.bold,
  italic: (s: TextStyle) => s.italic,
  caps: (s: TextStyle) => s.caps ?? "none",
  underlineOn: (s: TextStyle) => s.underline !== "none",
  underline: (s: TextStyle) => s.underline,
  strike: (s: TextStyle) => s.strike,
  baseline: (s: TextStyle) => s.baseline,
  characterSpacing: (s: TextStyle) => s.characterSpacing,
  link: (s: TextStyle) => s.link?.url ?? "",
};
const PARAGRAPH_VALUES = {
  align: (p: Paragraph) => p.align,
  bullet: (p: Paragraph) => p.bullet.kind,
  lineSpacing: (p: Paragraph) => p.lineSpacing,
  spaceBefore: (p: Paragraph) => p.spaceBefore,
  spaceAfter: (p: Paragraph) => p.spaceAfter,
  marginLeft: (p: Paragraph) => p.marginLeft,
  marker: (p: Paragraph) => p.marginLeft + p.indent,
};
const BODY_VALUES = {
  anchor: (b: TextBody) => b.anchor,
  vertical: (b: TextBody) => b.vertical ?? "horz",
};

/** Adds the keys of the values that differ between two formats. */
function addMixed<T>(mixed: Set<string>, values: Readonly<Record<string, (format: T) => unknown>>, one: T, other: T): void {
  if (one === other) return;
  for (const [key, value] of Object.entries(values)) if (!mixed.has(key) && !sameJson(value(one), value(other))) mixed.add(key);
}

/** The styles of the characters in a range, or the style that typing takes when it holds none, and its paragraphs. */
function rangeFormats(body: TextBody, target: TextTarget): { styles: TextStyle[]; paragraphs: Paragraph[] } {
  const from = target.from ?? 0,
    to = target.to ?? textLength(body);
  const styles: TextStyle[] = [],
    paragraphs: Paragraph[] = [];
  let start = 0;
  for (const paragraph of body.paragraphs) {
    const end = start + paragraphLength(paragraph);
    // The range ends before the paragraph whose start is its end, as when a paragraph is formatted.
    if (from <= end && (start < to || start === from || target.to === undefined)) {
      paragraphs.push(paragraph);
      let position = start;
      for (const inline of paragraph.inlines) {
        const next = position + inlineLength(inline);
        if (position < to && next > from) styles.push(inline.style);
        position = next;
      }
    }
    start = end + 1;
  }
  return { styles: styles.length ? styles : [styleAt(body, from)], paragraphs };
}

/** What differs within the text of the targets: the format of the characters, of the paragraphs, or of the text boxes. */
export function mixedTextKeys(deck: Deck, targets: readonly TextTarget[]): Set<MixedTextKey> {
  const mixed = new Set<MixedTextKey>();
  let first: { style: TextStyle; paragraph: Paragraph; body: TextBody } | undefined;
  for (const target of targets) {
    const body = getTextBody(deck, target.elementId, target.cellId, target.textSlot);
    const { styles, paragraphs } = rangeFormats(body, target);
    first ??= { style: styles[0]!, paragraph: paragraphs[0]!, body };
    for (const style of styles) addMixed(mixed, STYLE_VALUES, style, first.style);
    for (const paragraph of paragraphs) addMixed(mixed, PARAGRAPH_VALUES, paragraph, first.paragraph);
    addMixed(mixed, BODY_VALUES, body, first.body);
  }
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

type SolidLine = Extract<Line, { kind: "solid" }>;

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

/** 四辺に同じ罫線を引く。太さが0なら罫線なし。 */
export function uniformCellBorders(color: Color, width: number): TableCell["borders"] {
  const line = width === 0 ? ({ kind: "none" } as const) : ({ kind: "solid", color, width, dash: "solid" } as const);
  return { left: line, right: line, top: line, bottom: line };
}

/** Gives each column and each row of a range the same size, and the table the frame that follows. A size left out stays. */
export function setTableRangeSize(table: TableElement, range: TableRange, size: { width?: number; height?: number }): Operation[] {
  const inside = (index: number, start: number, span: number) => index >= start && index < start + span;
  const columns = table.columns.map((column, i) =>
    size.width !== undefined && inside(i, range.column, range.columnSpan) ? { ...column, width: size.width } : column,
  );
  const rows = table.rows.map((row, i) =>
    size.height !== undefined && inside(i, range.row, range.rowSpan) ? { ...row, height: size.height } : row,
  );
  const frame = {
    ...table.frame,
    cx: columns.reduce((sum, column) => sum + column.width, 0),
    cy: rows.reduce((sum, row) => sum + row.height, 0),
  };
  return setProps([table], { columns, rows, frame });
}
