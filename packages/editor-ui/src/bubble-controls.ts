// What the bubble shows for each kind of selection: the table of its groups, and a builder for each control that reads the
// selection and leaves the control out where it would do nothing.
import { COMMAND_NAMES, editFailed, type SlideCanvas, shapingKeys, TEXT_SIZES, textKeys } from "@ptica/canvas";
import {
  applyColorEdit,
  applyFillEdit,
  applyLineEdit,
  type Color,
  type Deck,
  type Fill,
  getTextBody,
  isLineGeometry,
  type Line,
  locateElement,
  type PaintEdit,
  patchLine,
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
import { actionGrid, actionList, segments } from "./bubble-popovers.ts";
import { BULLET_KINDS, changeBulletLevel, LEVEL_NAMES, newBullet, type ParagraphProps } from "./bullet-properties.ts";
import type { PaintSource } from "./color-field.ts";
import type { IconName } from "./editor-shell.ts";
import { descriptionField } from "./element-info.ts";
import { isTextBox } from "./element-sections.ts";
import type { EditorUiBubbleControl } from "./extensions.ts";
import { elementFill, fillEdit, fillSource, sampleFill } from "./fill-properties.ts";
import type { GradientStopState } from "./gradient-fields.ts";
import { type ControlKeys, type PropertyIconName, TEXT_ALIGN_ITEMS, TEXT_ANCHOR_ITEMS } from "./icon-controls.ts";
import {
  dashPicture,
  isConnector,
  LINE_DASHES,
  LINE_ENDS,
  LINE_SIDES,
  lineEdit,
  lineEndChoices,
  lineFields,
  lineFormat,
  lineSource,
  linesOf,
  lineWidthField,
  routeChoices,
  routeName,
  WIDTH_ITEMS,
} from "./line-properties.ts";
import { type ListItem, listBox } from "./list.ts";
import type { PlacePopover } from "./popover.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import {
  cellFillSource,
  cellFills,
  editCellFill,
  type IconItem,
  type TableBorderPen,
  tableActions,
  tableBorderFields,
} from "./table-properties.ts";
import { sizeField } from "./text-properties.ts";
import { measure, shownNumber, storedNumber } from "./units.ts";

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
  /** What the color popover offers besides one color, as for the same field of the panel. */
  readonly source?: PaintSource;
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
  /** Opens a popover that the editor has once for several places, and closes it again. */
  readonly toggle?: (button: HTMLElement, place: PlacePopover) => void;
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
  /** Opens the popover for the link of the selected text. */
  readonly toggleLink: NonNullable<BubbleControl["toggle"]>;
  /** Whether the element has a format of its own. An item of a SmartArt group takes it from the group. */
  styled(element: SlideElement): boolean;
  /** The stop of a gradient that the person works on, in the panel and here. */
  readonly gradientStop: GradientStopState;
}

type BubbleKind =
  | "shape"
  | "textBox"
  | "text"
  | "image"
  | "crop"
  | "vertices"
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
  shape: [["fill", "line"], ["points"], [...TEXT, "align", "bullets"], ["brush"]],
  textBox: [[...TEXT, "align", "bullets", "link"], ["fill", "line"], ["brush"]],
  text: [[...TEXT, "align", "bullets", "link"]],
  image: [["replace", "crop"], ["line"], ["description"], ["brush"]],
  crop: [["cover", "contain"], ["cancelCropping"]],
  vertices: [["removePoint", "straightenPoint"]],
  table: [["cellFill", "borders"], [...TEXT, "align"], ["rowsAndColumns"], ["brush"]],
  cells: [["cellFill", "borders"], [...TEXT, "align"], ["rowsAndColumns", "merge"], ["brush"]],
  line: [["lineColor", "lineWidth", "lineDash"], ["lineStart", "lineEnd"], ["route"], ["brush"]],
  several: [["arrange", "group"], ["fill", "line"], [...TEXT], ["brush"]],
  group: [["ungroup", "arrange"]],
  extension: [["extension"], [...TEXT, "align", "bullets"], ["brush"]],
  other: [[...TEXT, "align", "bullets"], ["brush"]],
};

const MIXED = "混在";

/** What the builders read of the selection. */
interface Selection extends BubbleContext {
  readonly kind: BubbleKind;
  readonly ids: readonly string[];
  readonly elements: readonly SlideElement[];
  readonly deck: Deck;
  readonly theme: Theme;
  readonly text: TextFormat | null;
}

const isLine = (element: SlideElement): element is ShapeElement => element.type === "shape" && isLineGeometry(element.geometry);
function kindOf(canvas: SlideCanvas, elements: readonly SlideElement[], extended: boolean): BubbleKind {
  const { mode, cells } = canvas.state;
  if (mode.kind === "text" || mode.kind === "crop" || mode.kind === "vertices") return mode.kind;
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
  const selection: Selection = {
    ...context,
    kind,
    ids,
    elements,
    deck,
    theme: deck.theme,
    text: mode.kind === "text" || allHaveText(canvas, elements) ? canvas.text.currentFormat() : null,
  };
  const groups = CONTENTS[kind]
    .map((names) =>
      names.flatMap((name) =>
        name === "extension" ? (declared ?? []).map((control) => declaredControl(control, selection)) : (CONTROLS[name](selection) ?? []),
      ),
    )
    .filter((group) => group.length);
  return { groups, typed: typedLength(canvas), ...((kind === "crop" || kind === "vertices") && { last: finishControl(canvas, kind) }) };
}

function declaredControl(
  { id, label, icon, text, reason, options, render, color, run }: EditorUiBubbleControl,
  { theme }: Selection,
): BubbleControl {
  return {
    id: `extension-${id}`,
    label,
    face: color ? { swatch: { paint: paintOf(color.value, theme) } } : { ...(icon && { icon }), text: text ?? label },
    reason,
    run: run && (() => run()),
    ...(color && {
      color: {
        label,
        hex: `#${resolveColor(color.value, theme)}`,
        color: color.value,
        mixed: false,
        change: (edit) => {
          if (edit.kind !== "none") color.choose((own) => applyColorEdit(own, edit));
        },
      },
    }),
    ...(render && { popover: (host: HTMLElement) => render(host) }),
    ...(options && {
      popover: (host: HTMLElement) => {
        const { items, value, picture, columns } = options;
        optionList(host, label, items, value, (value) => options.choose(value), picture, columns);
      },
    }),
  };
}

/** Options of which one holds, in a popover that stays open. No option is marked when value is undefined. */
function optionList(
  host: HTMLElement,
  label: string,
  options: readonly (readonly [string, string])[],
  value: string | undefined,
  choose: (value: string) => void,
  picture?: (value: string, doc: Document) => Node,
  columns?: number,
): void {
  const items = options.map(([value, label]): ListItem => ({ value, label, ...(picture && { picture: (doc) => picture(value, doc) }) }));
  listBox(host, { label, items, value, choose, columns });
}

/** A command of the canvas. */
function menuControl({ canvas }: Selection, id: string, face: BubbleFace): BubbleControl | undefined {
  const found = canvas.menu.command(id);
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

function fillPaint(fill: Fill, { canvas, deck, theme }: Selection): Paint {
  if (fill.kind === "none") return { css: null, main: "transparent" };
  if (fill.kind === "solid") return { css: paintOf(fill.color, theme), main: cssColor(fill.color, theme) };
  return {
    css: sampleFill(canvas, deck, fill),
    main: fill.kind === "image" ? "#bbb" : cssColor(fill.kind === "gradient" ? fill.stops[0]!.color : fill.foreground, theme),
  };
}

const linePaint = (line: Line, theme: Theme): Paint =>
  line.kind === "none" ? { css: null, main: "transparent" } : { css: paintOf(line.color, theme), main: cssColor(line.color, theme) };

const distinct = <T>(values: readonly T[]): T[] => [...new Map(values.map((value) => [JSON.stringify(value), value])).values()];

function fillControl(
  selection: Selection,
  {
    id,
    label,
    fills,
    source,
    change,
  }: { id: string; label: string; fills: readonly Fill[]; source: PaintSource; change: (edit: PaintEdit) => void },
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
      source,
      change,
    },
  };
}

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

function lineEndControl(selection: Selection, id: string, end: "headEnd" | "tailEnd"): BubbleControl | undefined {
  const line = solid(selection);
  if (!line) return undefined;
  const label = LINE_SIDES[end];
  return {
    id,
    label,
    state: LINE_ENDS.find(([type]) => type === line[end].type)?.[1],
    face: { text: label },
    popover: (host) => lineEndChoices(host, line, end, (change) => selection.edit(lineEdit(selection.ids, change), "線の変更")),
  };
}

const CONTROLS = {
  fill(selection) {
    const { canvas, deck, ids, elements, edit, styled, gradientStop } = selection;
    const target = elements.every(styled) ? elementFill(canvas, deck, ids, edit, gradientStop) : undefined;
    if (!target) return undefined;
    return fillControl(selection, {
      source: fillSource(target),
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
    const own = lineFormat(lines);
    return {
      id: "line",
      label: "線",
      state: own.mixed.size ? MIXED : own.shown.kind === "none" ? "線なし" : undefined,
      face: { swatch: { ring: true, paint: swatchOf(distinct(lines.map((line) => linePaint(line, theme)))) } },
      popover: (host) => lineFields(new PropertyFields(host), own, deck, (change) => edit(lineEdit(ids, change), "線の変更")),
    };
  },
  size(selection) {
    const { text } = selection;
    if (!text) return undefined;
    const mixed = text.mixed.has("size");
    const { size } = text.style;
    const set = (size: number) => format(selection, { size });
    return {
      id: "size",
      label: "大きさ",
      face: { text: mixed ? MIXED : shownNumber(size, "textPt") },
      popover: (host) => {
        const fields = new PropertyFields(host);
        sizeField(fields, size, mixed, "大きさ", false);
        fields.onChange(() => set(fields.stored("size")));
        listBox(host, {
          label: "大きさの候補",
          items: TEXT_SIZES.map((size) => ({ value: String(size), label: `${size} pt` })),
          value: mixed ? undefined : shownNumber(size, "textPt"),
          choose: (value) => set(storedNumber(Number(value), "textPt")),
        });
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
        segments(host, "揃え", TEXT_ALIGN_ITEMS, mixed ? undefined : align, (value) => format(selection, {}, { align: value }));
        segments(host, "上下", TEXT_ANCHOR_ITEMS, text.mixed.has("anchor") ? undefined : anchor, (value) =>
          format(selection, {}, {}, value),
        );
      },
    };
  },
  link({ text, toggleLink }) {
    if (!text) return undefined;
    const mixed = text.mixed.has("link");
    return {
      id: "link",
      label: COMMAND_NAMES.link,
      keys: textKeys.presses("link")[0],
      state: mixed ? MIXED : undefined,
      face: { icon: "link" },
      pressed: mixed ? "mixed" : text.style.link !== undefined,
      toggle: toggleLink,
    };
  },
  bullets(selection) {
    const { text, canvas, edit } = selection;
    if (!text) return undefined;
    const { bullet } = text.paragraph;
    const mixed = text.mixed.has("bullet");
    const level = (id: string, label: string, icon: PropertyIconName, direction: -1 | 1): IconItem => ({
      id,
      label,
      icon,
      run: () => changeBulletLevel(canvas, edit, direction),
    });
    return {
      id: "bullets",
      label: "箇条書き",
      state: mixed ? MIXED : bullet.kind === "none" ? undefined : bullet.kind === "number" ? "番号" : "記号",
      face: { icon: "bullets" },
      pressed: mixed ? "mixed" : bullet.kind !== "none",
      popover: (host) => {
        segments(host, "箇条書き", BULLET_KINDS, mixed || bullet.kind === "image" ? undefined : bullet.kind, (kind) =>
          format(selection, {}, { bullet: newBullet(kind) }),
        );
        actionGrid(host, "箇条書きの段", [level("outdent", LEVEL_NAMES.up, "outdent", -1), level("indent", LEVEL_NAMES.down, "indent", 1)]);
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
      label: COMMAND_NAMES["copy-format"],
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
  cancelCropping: ({ canvas }) => ({
    id: "cancel-crop",
    label: "やめる",
    keys: shapingKeys.presses("cancel")[0],
    face: { text: "やめる" },
    run: () => canvas.cancelCropping(),
  }),
  points: (selection) => menuControl(selection, "edit-points", { text: "点を編集" }),
  removePoint: (selection) => menuControl(selection, "remove-point", { text: "点を消す" }),
  straightenPoint: (selection) => menuControl(selection, "straighten-point", { text: "まっすぐにする" }),
  description({ elements, edit }) {
    const [element] = elements;
    return {
      id: "description",
      label: "代替テキスト",
      state: element!.description ? undefined : "未入力",
      face: { text: "代替テキスト" },
      popover: (host) => descriptionField(new PropertyFields(host), element!, edit),
    };
  },
  cellFill(selection) {
    const [table] = selection.elements;
    if (table?.type !== "table") return undefined;
    const fills = cellFills(selection.canvas, table);
    return fillControl(selection, {
      id: "cell-fill",
      label: "セルの塗り",
      fills,
      source: cellFillSource(selection.canvas, table.id, fills[0]!),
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
          // Merging has a button of its own. Its separator goes with it.
          tableActions(canvas)
            .filter((item) => item?.id !== "merge-cells" && item?.id !== "split-cell")
            .filter((item, i, items) => item || items[i + 1]),
          close,
        ),
    };
  },
  merge(selection) {
    const { menu } = selection.canvas;
    const merged = menu.command("merge-cells")?.disabled === true && menu.command("split-cell")?.disabled === false;
    return merged
      ? menuControl(selection, "split-cell", { icon: "splitCell" })
      : menuControl(selection, "merge-cells", { icon: "mergeCells" });
  },
  lineColor(selection) {
    const own = lineFormat(linesOf(selection.elements));
    const line = own.shown;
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
        source: lineSource(own, (change) => selection.edit(lineEdit(selection.ids, change), "線の変更")),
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
    const { width } = line;
    const set = (width: number) =>
      selection.edit(
        lineEdit(selection.ids, (own) => patchLine(own, { width })),
        "線の変更",
      );
    return {
      id: "line-width",
      label: "太さ",
      face: { text: measure(width, "pt") },
      popover: (host) => {
        const fields = new PropertyFields(host);
        lineWidthField(fields, width, false, "太さ", false);
        fields.onChange(() => set(fields.stored("lineWidth")));
        listBox(host, {
          label: "太さの候補",
          items: WIDTH_ITEMS,
          value: shownNumber(width, "pt"),
          choose: (value) => set(storedNumber(Number(value), "pt")),
        });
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
        optionList(
          host,
          "線の種類",
          LINE_DASHES,
          line.dash,
          (dash) =>
            selection.edit(
              lineEdit(selection.ids, (own) => patchLine(own, { dash: dash as typeof line.dash })),
              "線の変更",
            ),
          dashPicture,
        ),
    };
  },
  lineStart: (selection) => lineEndControl(selection, "line-start", "headEnd"),
  lineEnd: (selection) => lineEndControl(selection, "line-end", "tailEnd"),
  route({ deck, elements, edit }) {
    const [line] = elements;
    if (!isConnector(line)) return undefined;
    return { id: "route", label: "経路", face: { text: routeName(line) }, popover: (host) => routeChoices(host, deck, line, edit) };
  },
  arrange({ canvas }) {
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
            const found = canvas.menu.command(id);
            return found ? [{ ...found, icon }] : [];
          }),
        ),
    };
  },
  group: (selection) => menuControl(selection, "group", { icon: "group", text: "グループ化" }),
  ungroup: (selection) => menuControl(selection, "ungroup", { icon: "ungroup", text: "グループ解除" }),
} satisfies Record<string, (selection: Selection) => BubbleControl | undefined>;

type ControlName = keyof typeof CONTROLS | "extension";

const finishControl = (canvas: SlideCanvas, mode: "crop" | "vertices"): BubbleControl => ({
  id: `finish-${mode}`,
  label: "完了",
  keys: shapingKeys.presses("finish")[0],
  face: { text: "完了" },
  outlined: true,
  run: () => canvas.exitMode(mode),
});
