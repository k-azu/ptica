// What the bubble shows for each kind of selection: the table of its groups, and a builder for each control that reads the
// selection and leaves the control out where it would do nothing.
import { editFailed, type MenuItem, type SlideCanvas } from "@ptica/canvas";
import {
  applyColorEdit,
  applyFillEdit,
  applyLineEdit,
  type Bullet,
  type Color,
  changeListLevel,
  type Deck,
  EMU_PER_POINT,
  type Fill,
  getTextBody,
  isLineGeometry,
  type Line,
  type LineEnd,
  locateElement,
  type PaintEdit,
  patchLine,
  points,
  resolveColor,
  type ShapeElement,
  type SlideElement,
  selectionFormat,
  type TextFormat,
  type TextStylePatch,
  type Theme,
  textLength,
  themedDeck,
  underlineFor,
} from "@ptica/core/engine";
import { cssColor } from "@ptica/renderer/adapter";
import { cssFill } from "@ptica/renderer/engine";
import { actionGrid, actionList, type BubbleOption, optionList, segments, valueGrid } from "./bubble-popovers.ts";
import type { ParagraphProps } from "./bullet-properties.ts";
import type { IconName } from "./editor-shell.ts";
import type { EditorUiBubbleControl } from "./extensions.ts";
import { type ControlKeys, glyph, type PropertyIconName, TEXT_ALIGN_ITEMS, TEXT_ANCHOR_ITEMS } from "./icon-controls.ts";
import { linePreview } from "./line-picker.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { fillEdit, LINE_DASHES, LINE_ENDS, lineEdit, lineFields, mixedLine } from "./shape-properties.ts";
import { cellFills, editCellFill, type IconItem, type TableBorderPen, tableActions, tableBorderFields } from "./table-properties.ts";

/** What a button of the bubble shows. One that opens a popover also gets an arrow, except beside a swatch. */
export interface BubbleFace {
  readonly icon?: PropertyIconName | IconName;
  readonly letter?: "bold" | "italic" | "underline" | "color";
  /** A CSS background, or null for the line under a letter whose color differs within the selection. */
  readonly bar?: string | null;
  /** paint is a CSS background, or null for none. A line shows as a ring. */
  readonly swatch?: { readonly paint: string | null; readonly ring?: boolean };
  readonly text?: string;
}

/** A color that the color picker changes. */
export interface BubbleColor {
  /** Names the color in the picker. */
  readonly label: string;
  readonly hex: string;
  /** The color with its opacity, or undefined when the paint is not one color. */
  readonly color?: Color | undefined;
  readonly mixed: boolean;
  /** Offers to take the paint away, in these words. */
  readonly none?: string;
  readonly empty?: boolean;
  change(edit: PaintEdit): void;
}

export interface BubbleControl {
  /** Unique in the bubble. A control keeps it while its values change, and with it its button and its open popover. */
  readonly id: string;
  readonly label: string;
  /** What the face alone does not say, such as 混在. */
  readonly state?: string | undefined;
  readonly keys?: ControlKeys | undefined;
  readonly face: BubbleFace;
  readonly pressed?: boolean | "mixed";
  /** Why it cannot be used now. */
  readonly reason?: string | undefined;
  /** What a press does, unless it opens a popover or the color picker. */
  readonly run?: (() => void) | undefined;
  readonly runTwice?: () => void;
  readonly color?: BubbleColor;
  /** Fills the popover, again each time that a value changes while it is open. */
  readonly popover?: (host: HTMLElement, close: () => void) => void;
  /** The one button with a frame, which ends what the person is doing. */
  readonly outlined?: boolean;
}

export interface BubbleContents {
  readonly groups: readonly (readonly BubbleControl[])[];
  /** What shows at any width, in place of そのほか where everything else fits. */
  readonly last?: BubbleControl;
  /** The length of the text being edited, which tells typing from a change of format. */
  readonly typed?: number | undefined;
}

export interface BubbleContext {
  readonly canvas: SlideCanvas;
  readonly edit: ApplyEdit;
  readonly pen: TableBorderPen;
  /** The line that the border buttons draw changed, and the document did not. */
  penChanged(): void;
  /** The controls that a UI extension declares for an element, or undefined when it is of no extension. */
  extension(element: SlideElement): readonly EditorUiBubbleControl[] | undefined;
  /** Whether the element has a format of its own. An item of a SmartArt group takes it from the group. */
  styled(element: SlideElement): boolean;
}

type BubbleKind =
  | "shape"
  | "textBox"
  | "text"
  | "image"
  | "crop"
  | "table"
  | "cells"
  | "line"
  | "several"
  | "group"
  | "extension"
  | "other";

const TEXT = ["size", "bold", "italic", "underline", "textColor"] as const;

/** The groups of controls, the most used first. A narrow bubble moves them into そのほか from the last one on. */
const CONTENTS: Readonly<Record<BubbleKind, readonly (readonly ControlName[])[]>> = {
  shape: [["fill", "line"], [...TEXT, "align", "bullets"], ["brush"]],
  textBox: [[...TEXT, "align", "bullets"], ["fill", "line"], ["brush"]],
  text: [[...TEXT, "align", "bullets"]],
  image: [["replace", "crop"], ["line"], ["description"], ["brush"]],
  crop: [["cover", "contain"]],
  table: [["cellFill", "borders"], [...TEXT, "align"], ["rowsAndColumns"], ["brush"]],
  cells: [["cellFill", "borders"], [...TEXT, "align"], ["rowsAndColumns", "merge"], ["brush"]],
  line: [["lineColor", "lineWidth", "lineDash"], ["lineStart", "lineEnd"], ["routing"], ["brush"]],
  several: [["arrange", "group"], ["fill", "line"], [...TEXT], ["brush"]],
  group: [["ungroup", "arrange"]],
  extension: [["extension"], [...TEXT, "align", "bullets"], ["brush"]],
  other: [[...TEXT, "align", "bullets"], ["brush"]],
};

const SIZES = [10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 96];
const LINE_WIDTHS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6, 8];
const ROUTINGS = [
  ["straight", "直線"],
  ["elbow", "折れ線"],
  ["auto", "自動折れ線"],
] as const;
const MIXED = "混在";

/** What the builders read of the selection. */
interface Selection extends BubbleContext {
  readonly kind: BubbleKind;
  readonly ids: readonly string[];
  readonly elements: readonly SlideElement[];
  readonly deck: Deck;
  readonly theme: Theme;
  readonly text: TextFormat | null;
  /** An item of the menu of the selection. */
  item(id: string): MenuItem | undefined;
}

const isLine = (element: SlideElement): element is ShapeElement => element.type === "shape" && isLineGeometry(element.geometry);
/** A box that is there for its text, also while it is empty. */
const isTextBox = (element: SlideElement) =>
  element.type === "shape" && !!element.text && (element.textBox === true || !!element.placeholder);

function kindOf(canvas: SlideCanvas, elements: readonly SlideElement[], extended: boolean): BubbleKind {
  const { mode, cells } = canvas.state;
  if (mode.kind === "text" || mode.kind === "crop") return mode.kind;
  const [element] = elements;
  if (elements.length > 1) return "several";
  if (extended) return "extension";
  switch (element!.type) {
    case "shape":
      return isLine(element!) ? "line" : isTextBox(element!) ? "textBox" : "shape";
    case "table":
      return cells ? "cells" : "table";
    case "custom":
      return "other";
    default:
      return element!.type;
  }
}

/** Whether every element shows text, so that a format of the text changes all of them. */
function allHaveText(canvas: SlideCanvas, elements: readonly SlideElement[]): boolean {
  const targets = new Set(canvas.text.targets().map(({ elementId }) => elementId));
  return elements.every(
    (element) =>
      targets.has(element.id) && (element.type !== "shape" || isTextBox(element) || (!!element.text && textLength(element.text) > 0)),
  );
}

function typedLength(canvas: SlideCanvas): number | undefined {
  if (canvas.state.mode.kind !== "text") return undefined;
  const [target] = canvas.text.targets();
  return target && textLength(getTextBody(canvas.editor.deck, target.elementId, target.cellId, target.textSlot));
}

/** The controls for what is selected, or undefined while nothing is. */
export function bubbleContents(context: BubbleContext): BubbleContents | undefined {
  const { canvas } = context;
  const { selection: ids, slideId, mode } = canvas.state;
  const deck = themedDeck(canvas.editor.drawingDeck(), slideId);
  const elements = ids.flatMap((id) => locateElement(deck, id)?.element ?? []);
  if (!elements.length) return undefined;
  const declared = elements.length === 1 ? context.extension(elements[0]!) : undefined;
  const kind = kindOf(canvas, elements, !!declared);
  let items: Map<string, MenuItem> | undefined;
  const selection: Selection = {
    ...context,
    kind,
    ids,
    elements,
    deck,
    theme: deck.theme,
    text: mode.kind === "text" || allHaveText(canvas, elements) ? canvas.text.currentFormat() : null,
    item(id) {
      items ??= new Map(
        canvas.menu
          .items()
          .flatMap((item) => [item, ...(item?.children ?? [])])
          .flatMap((item) => (item?.id ? [[item.id, item] as const] : [])),
      );
      return items.get(id);
    },
  };
  const groups = CONTENTS[kind]
    .map((names) =>
      names.flatMap((name) => (name === "extension" ? (declared ?? []).map(declaredControl) : (CONTROLS[name](selection) ?? []))),
    )
    .filter((group) => group.length);
  return { groups, typed: typedLength(canvas), ...(kind === "crop" && { last: finishCrop(selection) }) };
}

function declaredControl({ id, label, icon, text, reason, options, run }: EditorUiBubbleControl): BubbleControl {
  return {
    id: `extension-${id}`,
    label,
    face: { ...(icon && { icon }), text: text ?? label },
    reason,
    run: run && (() => run()),
    ...(options && {
      popover: (host: HTMLElement) =>
        optionList(
          host,
          label,
          options.items.map(([value, text]) => ({ value, label: text })),
          options.value,
          (value) => options.choose(value),
        ),
    }),
  };
}

/** A press of an item of the menu, as it is at that moment. */
function menuControl({ item }: Selection, id: string, face: BubbleFace): BubbleControl | undefined {
  const found = item(id);
  if (!found) return undefined;
  const { label, disabled, reason, run } = found;
  return { id, label, face, run, ...(disabled && { reason: reason ?? `${label}は使えません` }) };
}

const paintOf = (color: Color, theme: Theme) => `linear-gradient(${cssColor(color, theme)} 0 0)`;

/** What a swatch shows of a fill or a line: a CSS background, or null for none, and the color that stands for it beside another. */
interface Paint {
  readonly css: string | null;
  readonly main: string;
}

/** One paint, or the first two when they differ, split from corner to corner. */
const swatchOf = ([first, second]: readonly Paint[]) =>
  second ? `linear-gradient(135deg, ${first!.main} 50%, ${second.main} 50%)` : first!.css;

const SWATCH = 16;

function fillPaint(fill: Fill, { canvas, deck, theme }: Selection): Paint {
  if (fill.kind === "none") return { css: null, main: "transparent" };
  if (fill.kind === "solid") return { css: paintOf(fill.color, theme), main: cssColor(fill.color, theme) };
  const asset = (id: string) => deck.assets.find((asset) => asset.id === id);
  const url = (id: string) => {
    const image = asset(id);
    return image && canvas.view.renderOptions().resolveAssetUrl?.(image);
  };
  return {
    css: cssFill(fill, theme, SWATCH, SWATCH, 0.5, url, asset),
    main: fill.kind === "image" ? "#bbb" : cssColor(fill.kind === "gradient" ? fill.stops[0]!.color : fill.foreground, theme),
  };
}

const linePaint = (line: Line, theme: Theme): Paint =>
  line.kind === "none" ? { css: null, main: "transparent" } : { css: paintOf(line.color, theme), main: cssColor(line.color, theme) };

const distinct = <T>(values: readonly T[]): T[] => [...new Map(values.map((value) => [JSON.stringify(value), value])).values()];

function fillControl(
  selection: Selection,
  { id, label, fills, change }: { id: string; label: string; fills: readonly Fill[]; change: (edit: PaintEdit) => void },
): BubbleControl {
  const [fill] = fills;
  const mixed = fills.length > 1;
  const color = fill!.kind === "solid" ? fill!.color : undefined;
  return {
    id,
    label,
    state: mixed ? MIXED : fill!.kind === "none" ? "塗りなし" : undefined,
    face: { swatch: { paint: swatchOf(fills.map((fill) => fillPaint(fill, selection))) } },
    color: {
      label: `${label}の色`,
      hex: color ? `#${resolveColor(color, selection.theme)}` : "#FFFFFF",
      color,
      mixed,
      none: "塗りなし",
      empty: !mixed && fill!.kind === "none",
      change,
    },
  };
}

const linesOf = (elements: readonly SlideElement[]) =>
  elements.flatMap((element) => (element.type === "shape" || element.type === "image" ? [element.line] : []));

/** The line of an element that is a line, or undefined where the document gives it none. */
const solid = ({ elements }: Selection) => {
  const line = linesOf(elements)[0];
  return line?.kind === "solid" ? line : undefined;
};

function format({ canvas }: Selection, style: TextStylePatch, paragraph?: ParagraphProps, anchor?: TextFormat["body"]["anchor"]): void {
  try {
    canvas.text.format(style, paragraph, anchor);
  } catch (error) {
    canvas.showFailure(editFailed("文字の書式"), error);
  }
}

function toggle(
  selection: Selection,
  key: "bold" | "italic" | "underline",
  label: string,
  read: (format: TextFormat) => boolean,
  patch: (on: boolean, format: TextFormat) => TextStylePatch,
): BubbleControl | undefined {
  const { text } = selection;
  if (!text) return undefined;
  const mixed = text.mixed.has(key === "underline" ? "underlineOn" : key);
  return {
    id: key,
    label,
    keys: key,
    state: mixed ? MIXED : undefined,
    face: { letter: key },
    pressed: mixed ? "mixed" : read(text),
    run: () => format(selection, patch(mixed || !read(text), text)),
  };
}

/** The line of a menu for each end or dash of a line, with a picture of it. */
const lineOptions = (options: readonly (readonly [string, string])[], kind: "dash" | "headEnd" | "tailEnd"): BubbleOption[] =>
  options.map(([value, label]) => ({ value, label, picture: (doc) => linePreview(doc, value, kind) }));

function lineEndControl(selection: Selection, id: string, label: string, end: "headEnd" | "tailEnd"): BubbleControl | undefined {
  const line = solid(selection);
  if (!line) return undefined;
  return {
    id,
    label,
    state: LINE_ENDS.find(([type]) => type === line[end].type)?.[1],
    face: { text: label },
    popover: (host) =>
      optionList(host, label, lineOptions(LINE_ENDS, end), line[end].type, (type) =>
        selection.edit(
          lineEdit(selection.ids, (own) => patchLine(own, { [end]: type as LineEnd["type"] })),
          "線の変更",
        ),
      ),
  };
}

const CONTROLS = {
  fill(selection) {
    const { deck, ids, elements, edit, styled } = selection;
    if (!elements.every(styled) || !selectionFormat(deck, ids).fill) return undefined;
    return fillControl(selection, {
      id: "fill",
      label: "塗り",
      fills: distinct(elements.map((element) => (element as ShapeElement).fill)),
      change: (change) =>
        edit(
          fillEdit(ids, (own) => applyFillEdit(own, change)),
          "塗りの変更",
        ),
    });
  },
  line({ deck, ids, elements, theme, edit, styled }) {
    if (!elements.every(styled) || !selectionFormat(deck, ids).line) return undefined;
    const lines = linesOf(elements);
    // With a line on some of the elements only, the fields start from the first of them.
    const shown = lines.find((line) => line.kind === "solid") ?? lines[0]!;
    const mixed = mixedLine(elements);
    return {
      id: "line",
      label: "線",
      state: mixed.size ? MIXED : shown.kind === "none" ? "線なし" : undefined,
      face: { swatch: { ring: true, paint: swatchOf(distinct(lines.map((line) => linePaint(line, theme)))) } },
      popover: (host) => {
        const fields = new PropertyFields(host);
        const next = lineFields(fields, shown, deck, false, { mixed });
        fields.onChange((event) => edit(lineEdit(ids, next(event)), "線の変更"));
      },
    };
  },
  size(selection) {
    const { text } = selection;
    if (!text) return undefined;
    const mixed = text.mixed.has("size");
    const size = text.style.size / 100;
    const set = (value: number) => format(selection, { size: Math.round(value * 100) });
    return {
      id: "size",
      label: "大きさ",
      face: { text: mixed ? MIXED : String(size) },
      popover: (host) => {
        const fields = new PropertyFields(host);
        const input = fields.input("size", "文字の大きさ(pt)", mixed ? "" : size, "number", { caption: "大きさ(pt)" });
        input.min = "1";
        input.max = "4000";
        if (mixed) input.placeholder = MIXED;
        fields.onChange(() => set(fields.number("size")));
        valueGrid(host, "大きさの候補", SIZES, mixed ? undefined : size, set);
      },
    };
  },
  bold: (selection) =>
    toggle(
      selection,
      "bold",
      "太字",
      ({ style }) => style.bold,
      (bold) => ({ bold }),
    ),
  italic: (selection) =>
    toggle(
      selection,
      "italic",
      "斜体",
      ({ style }) => style.italic,
      (italic) => ({ italic }),
    ),
  underline: (selection) =>
    toggle(
      selection,
      "underline",
      "下線",
      ({ style }) => style.underline !== "none",
      (on, { style }) => ({ underline: underlineFor(style, on) }),
    ),
  textColor({ text, theme, canvas }) {
    if (!text) return undefined;
    const mixed = text.mixed.has("color");
    const { color } = text.style;
    return {
      id: "text-color",
      label: "文字の色",
      state: mixed ? MIXED : undefined,
      face: { letter: "color", bar: mixed ? null : paintOf(color, theme) },
      color: {
        label: "文字の色",
        hex: `#${resolveColor(color, theme)}`,
        color,
        mixed,
        change: (edit) => {
          if (edit.kind !== "none") canvas.text.formatColor((own) => applyColorEdit(own, edit));
        },
      },
    };
  },
  align(selection) {
    const { text } = selection;
    if (!text) return undefined;
    const { align } = text.paragraph,
      { anchor } = text.body;
    const mixed = text.mixed.has("align");
    return {
      id: "align",
      label: "揃え",
      state: mixed ? MIXED : TEXT_ALIGN_ITEMS[align].label,
      face: { icon: TEXT_ALIGN_ITEMS[mixed ? "left" : align].icon },
      popover: (host) => {
        segments(host, "文字の横揃え", TEXT_ALIGN_ITEMS, mixed ? undefined : align, (value) => format(selection, {}, { align: value }));
        segments(host, "文字の縦揃え", TEXT_ANCHOR_ITEMS, text.mixed.has("anchor") ? undefined : anchor, (value) =>
          format(selection, {}, {}, value),
        );
      },
    };
  },
  bullets(selection) {
    const { text, canvas, edit } = selection;
    if (!text) return undefined;
    const { bullet } = text.paragraph;
    const mixed = text.mixed.has("bullet");
    const bullets: Record<"none" | "char" | "number", Bullet> = {
      none: { kind: "none" },
      char: { kind: "char", char: "•", size: 100000, font: { kind: "name", value: "Arial" } },
      number: { kind: "number", scheme: "arabicPeriod", startAt: 1 },
    };
    const level = (id: string, label: string, icon: PropertyIconName, direction: -1 | 1): IconItem => ({
      id,
      label,
      icon,
      run: () => edit((deck) => canvas.text.targets().flatMap((target) => changeListLevel(deck, target, direction)), "箇条書きの階層変更"),
    });
    return {
      id: "bullets",
      label: "箇条書き",
      state: mixed ? MIXED : bullet.kind === "none" ? undefined : bullet.kind === "number" ? "番号" : "記号",
      face: { icon: "bullets" },
      pressed: mixed ? "mixed" : bullet.kind !== "none",
      popover: (host) => {
        const letter = (text: string) => () => glyph(host.ownerDocument, text, { fontSize: "12px" });
        const kinds = {
          none: { icon: letter("なし"), label: "箇条書きなし" },
          char: { icon: "bullets", label: "記号の箇条書き" },
          number: { icon: letter("1."), label: "番号の箇条書き" },
        } as const;
        segments(host, "箇条書きの種類", kinds, mixed || bullet.kind === "image" ? undefined : bullet.kind, (kind) =>
          format(selection, {}, { bullet: bullets[kind] }),
        );
        actionGrid(host, "箇条書きの階層", [
          level("outdent", "箇条書きの階層を上げる", "outdent", -1),
          level("indent", "箇条書きの階層を下げる", "indent", 1),
        ]);
      },
    };
  },
  brush({ canvas, elements }) {
    const [first] = elements;
    // The canvas takes the format of the first element, and has none to take from a group or a chart.
    const copies = first!.type === "custom" ? canvas.text.targets().length > 0 : first!.type !== "group";
    if (!copies) return undefined;
    const { brush } = canvas.state;
    return {
      id: "brush",
      label: "書式のコピー",
      keys: "copyFormat",
      face: { icon: "brush" },
      pressed: brush !== null,
      // One press copies the format once, and two copy it until Escape, as in PowerPoint.
      run: () => {
        if (canvas.state.brush) canvas.setFormatBrush(null);
        else canvas.copyFormat("once");
      },
      runTwice: () => void canvas.copyFormat("sticky"),
    };
  },
  replace: (selection) => menuControl(selection, "replace-image", { icon: "replace", text: "差し替え" }),
  crop: (selection) => menuControl(selection, "crop-image", { icon: "crop", text: "切り抜き" }),
  cover: (selection) => menuControl(selection, "cover-image", { text: "枠いっぱい" }),
  contain: (selection) => menuControl(selection, "contain-image", { text: "全体を表示" }),
  description({ elements, edit }) {
    const { id, description } = elements[0]!;
    return {
      id: "description",
      label: "代替テキスト",
      state: description ? undefined : "未入力",
      face: { text: "代替テキスト" },
      popover: (host) => {
        const fields = new PropertyFields(host);
        const field = fields.textarea("description", "代替テキスト", description, { rows: 3, wide: true });
        field.maxLength = 4096;
        field.placeholder = "画像や図形の内容を短く説明します";
        fields.onChange(() =>
          edit(
            () => [{ type: "setElementProps", elementId: id, props: { description: fields.value("description") } }],
            "代替テキストの変更",
          ),
        );
      },
    };
  },
  cellFill(selection) {
    const [table] = selection.elements;
    if (table?.type !== "table") return undefined;
    return fillControl(selection, {
      id: "cell-fill",
      label: "セルの塗り",
      fills: cellFills(selection.canvas, table),
      change: (edit) => editCellFill(selection.canvas, table.id, edit),
    });
  },
  borders({ elements, canvas, pen, penChanged }) {
    const [table] = elements;
    if (table?.type !== "table") return undefined;
    return {
      id: "borders",
      label: "罫線",
      face: { icon: "borderAll" },
      popover: (host) => tableBorderFields(new PropertyFields(host), canvas, table, pen, penChanged),
    };
  },
  rowsAndColumns({ canvas }) {
    return {
      id: "rows-and-columns",
      label: "行と列",
      face: { text: "行と列" },
      popover: (host, close) =>
        actionList(
          host,
          "行と列",
          tableActions(canvas).filter((item) => item?.id !== "merge-cells" && item?.id !== "split-cell"),
          close,
        ),
    };
  },
  merge(selection) {
    const merged = selection.item("merge-cells")?.disabled === true && selection.item("split-cell")?.disabled === false;
    return merged
      ? menuControl(selection, "split-cell", { icon: "splitCell" })
      : menuControl(selection, "merge-cells", { icon: "mergeCells" });
  },
  lineColor(selection) {
    const line = linesOf(selection.elements)[0]!;
    // A line without a color does not show, and a color brings it back.
    const color = line.kind === "solid" ? line.color : undefined;
    return {
      id: "line-color",
      label: "色",
      state: color ? undefined : "線なし",
      face: { swatch: { ring: true, paint: linePaint(line, selection.theme).css } },
      color: {
        label: "線の色",
        hex: color ? `#${resolveColor(color, selection.theme)}` : "#000000",
        color,
        mixed: false,
        empty: !color,
        change: (edit) =>
          selection.edit(
            lineEdit(selection.ids, (own) => applyLineEdit(own, edit)),
            "線の変更",
          ),
      },
    };
  },
  lineWidth(selection) {
    const line = solid(selection);
    if (!line) return undefined;
    const width = Math.round((line.width / EMU_PER_POINT) * 100) / 100;
    const set = (value: number) =>
      selection.edit(
        lineEdit(selection.ids, (own) => patchLine(own, { width: points(value) })),
        "線の変更",
      );
    return {
      id: "line-width",
      label: "太さ",
      face: { text: `${width} pt` },
      popover: (host) => {
        const fields = new PropertyFields(host);
        fields.input("lineWidth", "線の太さ(pt)", width, "number", { caption: "太さ(pt)" }).min = "0";
        fields.onChange(() => set(fields.number("lineWidth")));
        valueGrid(host, "太さの候補", LINE_WIDTHS, width, set);
      },
    };
  },
  lineDash(selection) {
    const line = solid(selection);
    if (!line) return undefined;
    return {
      id: "line-dash",
      label: "種類",
      state: LINE_DASHES.find(([dash]) => dash === line.dash)?.[1],
      face: { icon: "lineStyle" },
      popover: (host) =>
        optionList(host, "種類", lineOptions(LINE_DASHES, "dash"), line.dash, (dash) =>
          selection.edit(
            lineEdit(selection.ids, (own) => patchLine(own, { dash: dash as typeof line.dash })),
            "線の変更",
          ),
        ),
    };
  },
  lineStart: (selection) => lineEndControl(selection, "line-start", "始点", "headEnd"),
  lineEnd: (selection) => lineEndControl(selection, "line-end", "終点", "tailEnd"),
  routing({ elements, edit }) {
    const [line] = elements;
    // An imported connector of another geometry keeps its own path.
    if (line?.type !== "shape" || line.geometry !== "line") return undefined;
    const routing = line.routing ?? "straight";
    return {
      id: "routing",
      label: "つなぎ方",
      face: { text: ROUTINGS.find(([value]) => value === routing)![1] },
      popover: (host) =>
        optionList(
          host,
          "つなぎ方",
          ROUTINGS.map(([value, label]) => ({ value, label })),
          routing,
          (value) => edit(() => [{ type: "setElementProps", elementId: line.id, props: { routing: value as typeof routing } }], "線の変更"),
        ),
    };
  },
  arrange({ item }) {
    const icons = {
      "align-left": "alignLeft",
      "align-center": "alignCenter",
      "align-right": "alignRight",
      "align-top": "alignTop",
      "align-middle": "alignMiddle",
      "align-bottom": "alignBottom",
      "distribute-horizontal": "distributeH",
      "distribute-vertical": "distributeV",
    } as const;
    return {
      id: "arrange",
      label: "整列",
      face: { icon: "alignLeft", text: "整列" },
      popover: (host) =>
        actionGrid(
          host,
          "整列",
          Object.entries(icons).flatMap(([id, icon]) => {
            const found = item(id);
            return found ? [{ ...found, icon }] : [];
          }),
        ),
    };
  },
  group: (selection) => menuControl(selection, "group", { icon: "group", text: "グループ化" }),
  ungroup: (selection) => menuControl(selection, "ungroup", { icon: "ungroup", text: "グループ解除" }),
} satisfies Record<string, (selection: Selection) => BubbleControl | undefined>;

type ControlName = keyof typeof CONTROLS | "extension";

const finishCrop = ({ canvas }: Selection): BubbleControl => ({
  id: "finish-crop",
  label: "完了",
  keys: { key: "Escape" },
  face: { text: "完了" },
  outlined: true,
  run: () => canvas.exitMode("crop"),
});
