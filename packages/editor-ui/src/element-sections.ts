// Which sections the format panel has for what is selected, in which order, and which are open from the start.
import { editFailed, type SlideCanvas } from "@ptica/canvas";
import {
  type Deck,
  getTextBody,
  isLineGeometry,
  mixedTextKeys,
  type ShapeElement,
  type SlideElement,
  selectionFormat,
  shapeOutline,
  type TextBody,
  textLength,
  themedDeck,
} from "@ptica/core/engine";
import { type ArrangeChoices, arrangeFields, arrangeSummary, placedElements } from "./arrange-properties.ts";
import { chooseBulletImage } from "./bullet-image.ts";
import { changeBulletLevel } from "./bullet-properties.ts";
import { descriptionField } from "./element-info.ts";
import type { ShowFailure } from "./failure.ts";
import { elementFill, fillField, fillSummary } from "./fill-properties.ts";
import type { FontSources } from "./font-picker.ts";
import type { GradientStopState } from "./gradient-fields.ts";
import { type PropertyIconName, propertyIcon } from "./icon-controls.ts";
import { imageFields } from "./image-properties.ts";
import {
  isConnector,
  lineEdit,
  lineEndFields,
  lineEndSummary,
  lineFields,
  lineFormat,
  lineSummary,
  linesOf,
  routeField,
} from "./line-properties.ts";
import { linkName } from "./link-popover.ts";
import { slidePageNumberFields } from "./page-numbering.ts";
import type { PanelSection } from "./panel-section.ts";
import type { ApplyEdit } from "./property-edit.ts";
import { PropertyFields } from "./property-fields.ts";
import { adjustmentSummary, outlineOf, shapeAdjustments, shapeFields } from "./shape-properties.ts";
import {
  cellFillField,
  cellFills,
  rowsAndColumnsFields,
  TABLE_LOOK,
  type TableBorderPen,
  tableBorderFields,
  tablePresetFields,
} from "./table-properties.ts";
import {
  autofitSummary,
  type EachSide,
  insetFields,
  TEXT_BOX_TITLE,
  textBoxFields,
  VERTICAL_NAME,
  verticalField,
  verticalSummary,
} from "./text-box-properties.ts";
import { characterFields, characterSummary, paragraphFields, paragraphSummary, type TextFields } from "./text-properties.ts";

export type SplitFields = "fonts" | "insets";

/** What the sections need of the panel. */
export interface SectionsContext {
  readonly canvas: SlideCanvas;
  readonly edit: ApplyEdit;
  readonly failed: ShowFailure;
  readonly designMode: boolean;
  /** Whether the bubble offers what the panel then leaves out. */
  readonly bubble: boolean;
  readonly pen: TableBorderPen;
  readonly gradientStop: GradientStopState;
  readonly arrange: ArrangeChoices;
  /** What the person wants in several fields also while one is enough: a font for each script, or an inset for each side. */
  readonly split: ReadonlySet<SplitFields>;
  setSplit(fields: SplitFields, on: boolean): void;
  fonts(): FontSources;
  /** The name of an element for the person, such as 図形. */
  nameOf(element: SlideElement): string;
  openDocument(): void;
  redraw(): void;
  /** Opens the popover for the link of the selected text at a control, or closes it. */
  toggleLink(control: HTMLElement): void;
}

interface Selection extends SectionsContext {
  readonly ids: readonly string[];
  readonly elements: readonly SlideElement[];
  /** The one element that is selected. */
  readonly element: SlideElement | undefined;
  readonly kind: ElementKind;
  /** With the theme of the slide. */
  readonly deck: Deck;
  readonly eachSide: EachSide;
  readonly text: { readonly fields: TextFields; readonly format: NonNullable<ReturnType<TextFields["format"]>> } | undefined;
}
type Section = Omit<PanelSection, "id">;
type SectionName = keyof typeof BUILDERS;
type ElementKind = "textBox" | "shape" | "line" | "image" | "table" | "cells" | "group" | "several" | "custom" | "text";

/** The sections of each kind in their order, and those that are open from the start. */
const SECTIONS: Readonly<Record<ElementKind, { readonly order: readonly SectionName[]; readonly open: readonly SectionName[] }>> = {
  textBox: {
    order: ["page-number", "text", "paragraph", "text-box", "fill", "line", "line-ends", "shape", "arrange", "description"],
    open: ["page-number", "text", "paragraph"],
  },
  shape: {
    order: ["page-number", "fill", "line", "line-ends", "shape", "text", "paragraph", "text-box", "arrange", "description"],
    open: ["page-number", "fill", "line", "text"],
  },
  line: {
    order: ["line", "line-ends", "shape", "arrange", "description"],
    open: ["line", "line-ends", "arrange"],
  },
  image: { order: ["image", "line", "shape", "arrange", "description"], open: ["image", "arrange"] },
  table: {
    order: ["table", "cell", "borders", "text", "paragraph", "rows-and-columns", "arrange", "description"],
    open: ["table", "cell", "borders"],
  },
  cells: {
    order: ["table", "cell", "borders", "text", "paragraph", "rows-and-columns", "arrange", "description"],
    open: ["table", "cell", "borders", "rows-and-columns"],
  },
  group: { order: ["children", "arrange", "description"], open: ["children", "arrange"] },
  several: { order: ["fill", "line", "text", "paragraph", "text-box", "arrange"], open: ["fill", "line", "text", "arrange"] },
  // The sections of the extension come first.
  custom: { order: ["text", "paragraph", "text-box", "arrange", "description"], open: [] },
  // While text is edited, its format comes first.
  text: {
    order: [
      "text",
      "paragraph",
      "text-box",
      "fill",
      "line",
      "line-ends",
      "shape",
      "table",
      "cell",
      "borders",
      "rows-and-columns",
      "arrange",
      "description",
    ],
    open: ["text", "paragraph"],
  },
};

const isLine = (element: SlideElement): boolean => element.type === "shape" && isLineGeometry(element.geometry);
/** A box that is there for its text, also while it is empty. */
export const isTextBox = (element: SlideElement): boolean =>
  element.type === "shape" && !!element.text && (element.textBox === true || !!element.placeholder);

export function elementKind(canvas: SlideCanvas, elements: readonly SlideElement[]): ElementKind {
  const [element] = elements;
  if (canvas.state.mode.kind === "text") return "text";
  if (elements.length !== 1) return "several";
  if (element!.type === "shape") return isLine(element!) ? "line" : isTextBox(element!) ? "textBox" : "shape";
  if (element!.type === "table") return canvas.state.cells ? "cells" : "table";
  return element!.type;
}

/** The sections of the selection that the editor itself has, without those that a parent of the element decides. */
export function elementSections(context: SectionsContext, elements: readonly SlideElement[], hidden: ReadonlySet<string>): PanelSection[] {
  const { canvas, split, setSplit } = context;
  const kind = elementKind(canvas, elements);
  const deck = themedDeck(canvas.editor.drawingDeck(), canvas.state.slideId);
  const selection: Selection = {
    ...context,
    ids: elements.map(({ id }) => id),
    elements,
    element: elements.length === 1 ? elements[0] : undefined,
    kind,
    deck,
    eachSide: { eachSide: split.has("insets"), setEachSide: (on) => setSplit("insets", on) },
    text: selectedText(context, elements, deck),
  };
  const { order, open } = SECTIONS[kind];
  return order.flatMap((id) => {
    const section = hidden.has(id) ? undefined : BUILDERS[id](selection);
    return section ? [{ id, open: open.includes(id), ...section }] : [];
  });
}

/** The format of the text that is selected, and the edits of its fields. An element without text has none to share. */
function selectedText(
  { canvas, split, setSplit, fonts, toggleLink }: SectionsContext,
  elements: readonly SlideElement[],
  deck: Deck,
): Selection["text"] {
  const targets = canvas.text.targets();
  const withText = new Set(targets.map(({ elementId }) => elementId));
  const format = withText.size && elements.every(({ id }) => withText.has(id)) ? canvas.text.currentFormat() : null;
  if (!format) return undefined;
  const fields: TextFields = {
    format: () => canvas.text.currentFormat(),
    mixed: mixedTextKeys(canvas.editor.drawingDeck(), targets),
    theme: deck.theme,
    fonts: fonts(),
    apply: (style, paragraph, anchor) => {
      try {
        canvas.text.format(style, paragraph, anchor);
      } catch (error) {
        canvas.showFailure(editFailed("文字の書式"), error);
      }
    },
    applyColor: (map) => canvas.text.formatColor(map),
    splitFonts: split.has("fonts"),
    onSplitFonts: (on) => setSplit("fonts", on),
    link: { name: (link) => linkName(deck, link), toggle: toggleLink },
  };
  return { fields, format };
}

const BUILDERS = {
  "page-number": ({ element, designMode, deck, canvas, edit, openDocument }) =>
    element?.type === "shape" && element.pageNumber && !designMode
      ? {
          title: "ページ番号",
          render: (host) => slidePageNumberFields(host, deck, canvas.state.slideId!, edit, openDocument),
        }
      : undefined,
  fill({ deck, ids, canvas, edit, gradientStop }) {
    const target = elementFill(canvas, deck, ids, edit, gradientStop);
    if (!target) return undefined;
    return {
      title: "塗り",
      summary: fillSummary(target.fill, target.mixed === true, deck),
      render: (host) => fillField(new PropertyFields(host), "塗りの色", target, { caption: "色" }),
    };
  },
  line({ deck, ids, elements, element, edit }) {
    if (!selectionFormat(deck, ids).line) return undefined;
    const format = lineFormat(linesOf(elements));
    return {
      title: "線",
      summary: lineSummary(format),
      render: (host) => {
        lineFields(new PropertyFields(host), format, deck, (change) => edit(lineEdit(ids, change), "線の変更"));
        if (isConnector(element)) routeField(new PropertyFields(host), deck, element, edit);
      },
    };
  },
  "line-ends"({ element, ids, edit }) {
    if (element?.type !== "shape" || element.line.kind === "none" || !showsEnds(element)) return undefined;
    const { line } = element;
    return {
      title: "両端",
      summary: lineEndSummary(line),
      render: (host) => lineEndFields(host, line, (change) => edit(lineEdit(ids, change), "線の変更")),
    };
  },
  shape({ element, edit }) {
    const outline = outlineOf(element);
    const adjustments = outline && shapeAdjustments(outline);
    if (!adjustments?.length) return undefined;
    return { title: "形", summary: adjustmentSummary(adjustments), render: (host) => shapeFields(host, outline!, adjustments, edit) };
  },
  text({ element, text, canvas, designMode, redraw }) {
    if (!text) return undefined;
    const { fields, format } = text;
    const levels = designMode && element?.type === "shape" && element.placeholder && canvas.state.mode.kind !== "text";
    return {
      title: "文字",
      summary: characterSummary(format, fields.mixed, fields.theme),
      // A shape without text has the format of what the person will type.
      ...(element?.type === "shape" && !isTextBox(element) && !textLength(format.body) && { open: false }),
      render: (host) => {
        if (levels && format.body.paragraphs.length > 1) levelField(host, canvas, element.id, format.body.paragraphs, redraw);
        characterFields(host, fields);
      },
    };
  },
  paragraph({ text, canvas, deck, edit, failed }) {
    if (!text) return undefined;
    const { fields, format } = text;
    return {
      title: "段落",
      summary: paragraphSummary(format, fields.mixed),
      render: (host) =>
        paragraphFields(host, fields, {
          images: deck.assets,
          imageUrl: (image) => canvas.view.renderOptions().resolveAssetUrl?.(image),
          importImage: () => chooseBulletImage(host.ownerDocument, canvas, failed),
          changeLevel: (direction) => {
            if (!canvas.state.busy) changeBulletLevel(canvas, edit, direction);
          },
        }),
    };
  },
  "text-box"({ element, text, canvas, edit, eachSide }) {
    // A table has the direction of its text in the section of its cells.
    if (!text || element?.type === "table") return undefined;
    const direction = [text.format.body.vertical ?? "horz", text.fields.mixed.has("vertical")] as const;
    const shape = element?.type === "shape" ? element : undefined;
    return {
      title: TEXT_BOX_TITLE,
      summary: shape?.text ? autofitSummary(shape.text) : verticalSummary(...direction),
      render: (host) => {
        if (shape?.text) textBoxFields(host, shape, edit, eachSide);
        verticalField(host, ...direction, (vertical) => setVertical(canvas, edit, vertical));
      },
    };
  },
  image: ({ element, canvas, edit }) =>
    element?.type === "image" ? { title: "画像", render: (host) => imageFields(host, canvas, element, edit) } : undefined,
  table: ({ element, canvas }) =>
    element?.type === "table" ? { title: TABLE_LOOK, render: (host) => tablePresetFields(host, canvas, element) } : undefined,
  cell({ element, text, canvas, deck, edit, eachSide }) {
    if (element?.type !== "table") return undefined;
    const [fill, ...others] = cellFills(canvas, element);
    return {
      title: "セル",
      summary: fillSummary(fill!, others.length > 0, deck),
      render: (host) => {
        cellFillField(host, canvas, element);
        const fold = new PropertyFields(host).details(`余白と${VERTICAL_NAME}`, "cell-text");
        const shown = new Set(canvas.text.targets().map(({ cellId }) => cellId));
        const insets = element.cells.flatMap((cell) => (shown.has(cell.id) ? [cell.text.insets] : []));
        if (insets.length) cellInsetFields(fold, insets, canvas, edit, eachSide);
        verticalField(fold, text?.format.body.vertical ?? "horz", text?.fields.mixed.has("vertical") === true, (vertical) =>
          setVertical(canvas, edit, vertical),
        );
      },
    };
  },
  borders: ({ element, canvas, pen }) =>
    element?.type === "table"
      ? { title: "罫線", render: (host) => tableBorderFields(new PropertyFields(host), canvas, element, pen) }
      : undefined,
  "rows-and-columns": ({ element, canvas, bubble }) =>
    element?.type === "table"
      ? {
          title: "行と列",
          summary: `${element.rows.length}行 ${element.columns.length}列`,
          render: (host) => rowsAndColumnsFields(host, canvas, element, bubble),
        }
      : undefined,
  children({ element, canvas, nameOf }) {
    if (element?.type !== "group") return undefined;
    const { children } = element;
    const select = (id: string) => {
      canvas.select([id]);
      canvas.focus();
    };
    return { title: `中身 ${children.length}`, render: (host) => childrenList(host, children, nameOf, select) };
  },
  arrange({ canvas, elements, ids, kind, edit, arrange }) {
    // Where the elements are on the slide, also when a group around them is turned.
    const placed = placedElements(canvas.editor.drawingDeck(), ids);
    if (placed.length !== elements.length) return undefined;
    return {
      title: "配置",
      summary: arrangeSummary(placed),
      render: (host) => arrangeFields(host, { kind, elements: placed, edit, choices: arrange }),
    };
  },
  description({ element, edit }) {
    if (!element) return undefined;
    const { description } = element;
    return {
      title: "代替テキスト",
      summary: description || "未入力",
      // Nobody but the author can tell what a picture shows.
      ...(element.type === "image" && !description && { open: true }),
      render: (host) => descriptionField(new PropertyFields(host), element, edit),
    };
  },
} satisfies Record<string, (selection: Selection) => Section | undefined>;

/** Whether the line of a shape has ends. A closed outline shows none, whatever the document says. */
const showsEnds = (shape: ShapeElement): boolean => shapeOutline(shape).paths.some(({ stroke, d }) => stroke && !/[zZ]\s*$/u.test(d));

/** The insets of the cells that formatting applies to, each of which keeps the sides that the person did not change. */
function cellInsetFields(
  parent: HTMLElement,
  held: readonly TextBody["insets"][],
  canvas: SlideCanvas,
  edit: ApplyEdit,
  eachSide: EachSide,
): void {
  const fields = new PropertyFields(parent);
  const changedInsets = insetFields(fields, held, eachSide);
  fields.onChange(() =>
    edit(
      (deck) =>
        canvas.text.targets().flatMap(({ elementId, cellId }) => {
          const insets = cellId && changedInsets(getTextBody(deck, elementId, cellId).insets);
          return insets ? [{ type: "setTextBodyProps", elementId, cellId, props: { insets } }] : [];
        }),
      "余白の変更",
    ),
  );
}

function setVertical(canvas: SlideCanvas, edit: ApplyEdit, vertical: Parameters<Parameters<typeof verticalField>[3]>[0]): void {
  edit(
    () =>
      canvas.text.targets().map(({ elementId, cellId, textSlot }) => ({
        type: "setTextBodyProps",
        elementId,
        ...(cellId && { cellId }),
        ...(textSlot && { textSlot }),
        props: { vertical },
      })),
    `${VERTICAL_NAME}の変更`,
  );
}

/** Which level of a placeholder the fields of a layout change. */
function levelField(
  host: HTMLElement,
  canvas: SlideCanvas,
  id: string,
  paragraphs: readonly { level: number }[],
  redraw: () => void,
): void {
  const level = new PropertyFields(host).select(
    "styleLevel",
    "書式を編集する階層",
    paragraphs.map((p, i) => [String(i), `第${p.level + 1}レベル`] as const),
    String(canvas.text.designLevel(id)),
    { caption: "階層", rebuildOnChange: false },
  );
  level.addEventListener("change", () => {
    canvas.text.setDesignLevel(id, Number(level.value));
    level.blur();
    redraw();
  });
}

function childIcon(element: SlideElement): PropertyIconName {
  switch (element.type) {
    case "shape":
      return isLineGeometry(element.geometry) ? "arrow" : isTextBox(element) ? "textBox" : "shape";
    case "image":
    case "table":
    case "group":
      return element.type;
    default:
      return "chartBar";
  }
}

/** What a group holds. A press selects one. */
function childrenList(
  host: HTMLElement,
  children: readonly SlideElement[],
  nameOf: (element: SlideElement) => string,
  select: (id: string) => void,
): void {
  const list = host.ownerDocument.createElement("ul");
  list.className = "pg-children";
  for (const child of children) {
    const item = host.ownerDocument.createElement("li");
    const button = host.ownerDocument.createElement("button");
    button.type = "button";
    const kind = nameOf(child);
    const name = host.ownerDocument.createElement("span");
    name.textContent = child.name && child.name !== kind ? `${kind}「${child.name}」` : kind;
    button.append(propertyIcon(host.ownerDocument, childIcon(child)), name);
    button.onclick = () => select(child.id);
    item.append(button);
    list.append(item);
  }
  host.append(list);
}
