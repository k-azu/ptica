import type { ExtensionRegistry } from "@ptica/core/app-api";
// LLM に渡す tool の定義。入力の JSON Schema は Core のスキーマから作るので、文書の型と食い違わない。
//
// 形は Anthropic の Messages API の tool（name・description・input_schema）に合わせている。
// 他の API では input_schema を parameters などに読み替えて使う。
// 図形のグループは入れ子になれる（再帰的なスキーマ）ので、strict モードの tool には使えない。
// 入力は createDeckTools の実行時に検証し、誤りは LLM が直せる形で返す。
import { HeaderFooter, Id, jsonSchemaOf, OperationError, Theme } from "@ptica/core/app-api";
import { Operation } from "@ptica/core/operations";
import { ConnectorRouting, LineEnd, MasterLayout, ShapeElement, SlideMaster } from "@ptica/core/schema";
import { type Static, type TSchema, Type } from "typebox";
import { ContentColor, ContentFont } from "./content-format.ts";
import { AddDesignContent, RemoveDesignElement, UpdateDesignContent } from "./design-content.ts";
import { annotationExample, nativeChartCreation, nativeChartExample } from "./edit-examples.ts";
import { FitText } from "./fit-text.ts";
import { AddContent, ComposeSlide, ReflowSlide, UpdateContent } from "./layout.ts";
import { compactSchema } from "./schema-compact.ts";
import { tableContentProperties } from "./table-content.ts";
import { ParagraphStyleInput, Rotation, TableCellInput, TextStyleInput } from "./unit-format.ts";
import { UpdateLayout } from "./update-layout.ts";

const Ids = Type.Array(Type.String(), { minItems: 1, description: "IDs of top-level elements on the slide" });

const SetPlainText = Type.Object(
  {
    type: Type.Literal("setPlainText"),
    cellId: Type.Optional(Id),
    textSlot: Type.Optional(Id),
    elementId: Type.String(),
    text: Type.String({ description: "Complete replacement text. A newline starts a new paragraph." }),
  },
  {
    additionalProperties: false,
    description:
      "Rebuild all paragraphs of a shape, cell, or custom element using the initial formatting. Use replaceAllText for partial replacements that preserve surrounding paragraphs and formatting.",
  },
);
const MoveBy = Type.Object(
  {
    type: Type.Literal("moveBy"),
    elementIds: Ids,
    dxPt: Type.Number({ minimum: -4032, maximum: 4032 }),
    dyPt: Type.Number({ minimum: -4032, maximum: 4032 }),
  },
  {
    additionalProperties: false,
    description: "Move elements in points. Positive values move right and down. Moving a group moves its children.",
  },
);
const Align = Type.Object(
  {
    type: Type.Literal("align"),
    relativeTo: Type.Optional(Type.Union([Type.Literal("selection"), Type.Literal("slide")])),
    elementIds: Ids,
    edge: Type.Union([
      Type.Literal("left"),
      Type.Literal("center"),
      Type.Literal("right"),
      Type.Literal("top"),
      Type.Literal("middle"),
      Type.Literal("bottom"),
    ]),
  },
  { additionalProperties: false, description: "Align element edges or centers using their visual bounds." },
);
const Distribute = Type.Object(
  {
    type: Type.Literal("distribute"),
    elementIds: Type.Array(Type.String(), { minItems: 3 }),
    axis: Type.Union([Type.Literal("horizontal"), Type.Literal("vertical")]),
  },
  { additionalProperties: false, description: "Distribute three or more elements at equal intervals." },
);

const index = Type.Integer({ minimum: 0 });
const count = Type.Integer({ minimum: 1 });
const sizePt = Type.Number({ minimum: 0.01, maximum: 4032 });
const axis = Type.Union([Type.Literal("row"), Type.Literal("column")]);
const mode = Type.Union([Type.Literal("contain"), Type.Literal("cover")]);
const pt = (description: string, minimum = -100000) => Type.Number({ minimum, maximum: 100000, description });
/** 追加先の位置・寸法（pt）と回転（度）。 */
export const Rect = Type.Object(
  {
    x: pt("Left edge in points from the top-left of the slide"),
    y: pt("Top edge in points"),
    width: pt("Width in points", 0.01),
    height: pt("Height in points", 0.01),
    rotation: Type.Optional(Rotation),
  },
  { additionalProperties: false, description: "Position and size in points, rotation in degrees" },
);
const destination = {
  slideId: Id,
  id: Id,
  rect: Rect,
};
const range = Type.Object({ row: index, column: index, rowSpan: count, columnSpan: count }, { additionalProperties: false });
const target = Type.Object(
  { elementId: Id, cellId: Type.Optional(Id), textSlot: Type.Optional(Id), from: Type.Optional(index), to: Type.Optional(index) },
  { additionalProperties: false },
);
const themeFonts = Type.Object(
  {
    major: Type.Optional(Type.Partial(Theme.properties.fonts.properties.major, { additionalProperties: false })),
    minor: Type.Optional(Type.Partial(Theme.properties.fonts.properties.minor, { additionalProperties: false })),
  },
  { additionalProperties: false, description: "Use major for headings and minor for body text." },
);
const placeholderLook = Type.Object(
  {
    fontSize: Type.Optional(Type.Number({ minimum: 1, maximum: 4000, description: "pt" })),
    fontFamily: Type.Optional(ContentFont),
    bold: Type.Optional(Type.Boolean()),
    color: Type.Optional(ContentColor),
    align: Type.Optional(Type.Union([Type.Literal("left"), Type.Literal("center"), Type.Literal("right")])),
  },
  { additionalProperties: false, description: "Text formatting inherited by slide placeholders" },
);
const connectorEnd = Type.Union([
  LineEnd.properties.type,
  Type.Object(
    {
      type: LineEnd.properties.type,
      width: Type.Optional(LineEnd.properties.width),
      length: Type.Optional(LineEnd.properties.length),
    },
    { additionalProperties: false },
  ),
]);
const connectorArrow = Type.Optional(
  Type.Object(
    { start: Type.Optional(connectorEnd), end: Type.Optional(connectorEnd) },
    {
      additionalProperties: false,
      description:
        "Specify each line end by shape, or by shape, width, and length. The size defaults to med. By default only the end has a triangle.",
    },
  ),
);
const connectorLine = Type.Optional(
  Type.Object(
    {
      color: Type.Optional(ContentColor),
      width: Type.Optional(Type.Number({ minimum: 0, maximum: 100, description: "pt" })),
      dash: Type.Optional(
        Type.Union([
          Type.Literal("solid"),
          Type.Literal("dash"),
          Type.Literal("sysDot"),
          Type.Literal("sysDash"),
          Type.Literal("dashDot"),
          Type.Literal("lgDash"),
        ]),
      ),
    },
    { additionalProperties: false },
  ),
);
const command = <T extends Record<string, import("typebox").TSchema>>(properties: T, description: string) =>
  Type.Object(properties, { additionalProperties: false, description });

/** UIと同じCoreの操作へ展開する。画像はホストが登録したassetIdを指定する。 */
export const COMMANDS = {
  addSection: command(
    { type: Type.Literal("addSection"), id: Id, name: Type.String({ minLength: 1, maxLength: 120 }), slideId: Id },
    "Start a section at the specified slide and include slides up to the next section.",
  ),
  renameSection: command(
    { type: Type.Literal("renameSection"), sectionId: Id, name: Type.String({ minLength: 1, maxLength: 120 }) },
    "Rename a section.",
  ),
  removeSection: command({ type: Type.Literal("removeSection"), sectionId: Id }, "Remove a section and keep its slides."),
  deleteSection: command({ type: Type.Literal("deleteSection"), sectionId: Id }, "Delete a section and all its slides."),
  moveSection: command(
    { type: Type.Literal("moveSection"), sectionId: Id, index },
    "Move a section with its slides. The section index is zero-based.",
  ),
  upsertSlideMaster: command(
    { type: Type.Literal("upsertSlideMaster"), master: SlideMaster },
    "Create or update a master with shared backgrounds, decorations, and placeholders. Slides inherit changes to position and formatting where they have no local override.",
  ),
  upsertMasterLayout: command(
    { type: Type.Literal("upsertMasterLayout"), layout: MasterLayout },
    "Create or update a layout belonging to a master.",
  ),
  createMasterLayout: command(
    { type: Type.Literal("createMasterLayout"), masterId: Id, id: Id, name: Type.String({ minLength: 1, maxLength: 120 }) },
    "Create a layout from the master placeholders.",
  ),
  applyMasterLayout: command(
    { type: Type.Literal("applyMasterLayout"), slideId: Id, layoutId: Id },
    "Apply layout placeholders to a slide and keep existing text.",
  ),
  resetMasterLayout: command(
    { type: Type.Literal("resetMasterLayout"), slideId: Id },
    "Reset placeholder positions and formatting while preserving their text.",
  ),
  deleteMasterLayout: command({ type: Type.Literal("deleteMasterLayout"), layoutId: Id }, "Delete an unused layout."),
  deleteSlideMaster: command(
    { type: Type.Literal("deleteSlideMaster"), masterId: Id },
    "Delete an unused master and its layouts. The operation rejects layouts in use or set as the default.",
  ),
  setPageNumbering: command(
    {
      type: Type.Literal("setPageNumbering"),
      enabled: Type.Boolean(),
      start: Type.Optional(Type.Integer({ minimum: 0, maximum: 9999 })),
      hideFirst: Type.Optional(Type.Boolean()),
    },
    "Configure page numbering. Hidden slides count. Use start:0 and hideFirst:true to hide the cover number and start the body at 1.",
  ),
  setSlideNumberVisibility: command(
    { type: Type.Literal("setSlideNumberVisibility"), slideId: Id, visible: Type.Boolean() },
    "Set page-number placeholder visibility for a slide. Use setPageNumbering to enable numbering for the deck.",
  ),
  replaceAllText: command(
    {
      type: Type.Literal("replaceAllText"),
      query: Type.String({ minLength: 1 }),
      replacement: Type.String(),
      slideId: Type.Optional(Id),
      elementId: Type.Optional(Id),
      cellId: Type.Optional(Id),
      matchCase: Type.Optional(Type.Boolean()),
      wholeWord: Type.Optional(Type.Boolean()),
    },
    "Replace matching text or numbers while preserving surrounding text and paragraphs. Limit the search with slideId, elementId, or cellId. A cellId requires an elementId. The default scope is the whole deck. Replacement text inherits the formatting of the first matched character.",
  ),
  setHeaderFooter: command(
    { type: Type.Literal("setHeaderFooter"), settings: HeaderFooter },
    "Set the deck footer and date and synchronize placeholders on existing and new slides. For date.mode auto, supply today's date in text.",
  ),
  setSlideHeaderFooter: command(
    {
      type: Type.Literal("setSlideHeaderFooter"),
      slideId: Id,
      kind: Type.Union([Type.Literal("footer"), Type.Literal("date")]),
      visible: Type.Boolean(),
    },
    "Add or remove the footer or date placeholder on this slide. Set its text with setHeaderFooter.",
  ),
  composeSlide: ComposeSlide,
  addContent: AddContent,
  reflowSlide: ReflowSlide,
  fitText: FitText,
  addDesignContent: AddDesignContent,
  updateDesignContent: UpdateDesignContent,
  removeDesignElement: RemoveDesignElement,
  updateContent: UpdateContent,
  updateLayout: UpdateLayout,
  setSpeakerNotes: command(
    { type: Type.Literal("setSpeakerNotes"), slideId: Id, text: Type.String() },
    "Replace the speaker notes. An empty string clears them. Read existing notes with read_deck and slideId.",
  ),
  setPlainText: SetPlainText,
  moveBy: MoveBy,
  align: Align,
  distribute: Distribute,
  groupElements: command({ type: Type.Literal("groupElements"), elementIds: Ids, id: Id }, "Group top-level elements on the same slide."),
  ungroupElements: command(
    { type: Type.Literal("ungroupElements"), elementIds: Ids },
    "Ungroup elements while preserving their appearance.",
  ),
  applyTablePreset: command(
    {
      type: Type.Literal("applyTablePreset"),
      elementId: Id,
      preset: Type.Union([Type.Literal("plain"), Type.Literal("header"), Type.Literal("banded")]),
    },
    "Apply a table style preset while preserving content and merged cells.",
  ),
  addConnector: command(
    {
      type: Type.Literal("addConnector"),
      id: Id,
      startId: Id,
      endId: Id,
      routing: Type.Optional(ConnectorRouting),
      startSide: Type.Optional(
        Type.Union([Type.Literal("auto"), Type.Literal("top"), Type.Literal("left"), Type.Literal("bottom"), Type.Literal("right")], {
          description: "Connection side. The default auto selects facing sides from the relative positions.",
        }),
      ),
      endSide: Type.Optional(
        Type.Union([Type.Literal("auto"), Type.Literal("top"), Type.Literal("left"), Type.Literal("bottom"), Type.Literal("right")], {
          description: "Connection side. The default auto selects facing sides from the relative positions.",
        }),
      ),
      arrow: connectorArrow,
      line: connectorLine,
      label: Type.Optional(
        Type.String({ minLength: 1, description: "Text centered on the line, created as a separate text element with ID <id>.label" }),
      ),
      labelFontSize: Type.Optional(Type.Number({ minimum: 1, maximum: 400, description: "Points. Default 12." })),
    },
    "Connect two elements with a line that follows them. Set the connection sides, elbow routing, line ends, stroke, or label.",
  ),
  annotateImage: command(
    {
      type: Type.Literal("annotateImage"),
      id: Id,
      imageId: { ...Id, description: "ID of a top-level image element returned by read_deck" },
      region: Type.Object(
        {
          x: Type.Number({ minimum: 0, maximum: 1000000 }),
          y: Type.Number({ minimum: 0, maximum: 1000000 }),
          width: Type.Number({ exclusiveMinimum: 0, maximum: 1000000 }),
          height: Type.Number({ exclusiveMinimum: 0, maximum: 1000000 }),
        },
        {
          additionalProperties: false,
          description: "Region in original image pixels from the top-left corner, independent of crop or scaling",
        },
      ),
      geometry: Type.Optional(
        Type.Union([Type.Literal("rect"), Type.Literal("roundRect"), Type.Literal("ellipse")], {
          description: "Outline shape. Default rect.",
        }),
      ),
      line: connectorLine,
      label: Type.Optional(
        Type.Object(
          {
            id: Type.Optional(Id),
            text: Type.String({ minLength: 1 }),
            x: Type.Optional(
              Type.Number({ minimum: -10000, maximum: 10000, description: "Points. Defaults to the side with space outside the image." }),
            ),
            y: Type.Optional(
              Type.Number({ minimum: -10000, maximum: 10000, description: "Points. Defaults to the vertical center of the outline." }),
            ),
            width: Type.Optional(Type.Number({ exclusiveMinimum: 0, maximum: 10000, description: "Points. Default 200." })),
            fontSize: Type.Optional(Type.Number({ minimum: 1, maximum: 400, description: "Points. Default 14." })),
          },
          {
            additionalProperties: false,
            description: "Caption connected to the outline by a line that follows both. The caption ID defaults to <id>.label.",
          },
        ),
      ),
      arrow: connectorArrow,
      routing: Type.Optional(ConnectorRouting),
    },
    "Outline part of an image and optionally connect a caption. The outline tracks image movement, scaling, and cropping. The connector follows the outline and caption.",
  ),
  addStandardMaster: command(
    {
      type: Type.Literal("addStandardMaster"),
      id: Id,
      name: Type.Optional(Type.String({ minLength: 1, maxLength: 120 })),
      colors: Type.Optional(Type.Partial(Theme.properties.colors, { additionalProperties: false })),
      fonts: Type.Optional(themeFonts),
      background: Type.Optional(ContentColor),
      title: Type.Optional(placeholderLook),
      body: Type.Optional(placeholderLook),
    },
    "Register an editable master and six layouts: <id>.layout1 title and body, 2 comparison, 3 image and caption, 4 section heading, 5 title only, and 6 blank. " +
      "Set the master palette and fonts with colors and fonts, the background with background, and placeholder text styles across layouts with title and body. The initial default is title and body.",
  ),
  setDefaultMasterLayout: command(
    { type: Type.Literal("setDefaultMasterLayout"), layoutId: Id },
    "Save the default layout for new slides. Existing slides keep their current layout.",
  ),
  addSlide: command(
    {
      type: Type.Literal("addSlide"),
      id: Id,
      index: Type.Optional(index),
      masterLayoutId: Type.Optional(Id),
      placeholders: Type.Optional(
        Type.Record(Type.String({ pattern: "^[a-zA-Z]+$" }), Type.Union([Type.String(), Type.Array(Type.String(), { maxItems: 1000 })]), {
          description:
            "Placeholder text by kind, such as title, body, or subTitle. For multiple paragraphs in ONE slot, use one string with newline separators. An array fills multiple slots of the same kind in order, one string per slot. Text inherits layout formatting.",
        }),
      ),
    },
    "Add a slide with layout placeholders. masterLayoutId defaults to the deck default. Select a blank layout explicitly for a blank slide. The index defaults to the end. Supply text with placeholders. For structured content inside a template, follow with composeSlide using slideId and withinPlaceholder, such as body.",
  ),
  duplicateSlide: command(
    {
      type: Type.Literal("duplicateSlide"),
      slideId: Id,
      id: Type.Optional(Id),
      title: Type.Optional(
        Type.Object(
          { elementId: Id, text: Type.String() },
          {
            additionalProperties: false,
            description: "Rename the duplicate only. Set elementId to the title element ID on the source slide.",
          },
        ),
      ),
    },
    "Duplicate a slide immediately after the original. Use title to rename only the copy. Edits using original element IDs affect the original slide.",
  ),
  reorderElements: command(
    {
      type: Type.Literal("reorderElements"),
      elementIds: Ids,
      order: Type.Union([Type.Literal("front"), Type.Literal("back")]),
    },
    "Move an element to the front or back of its stacking order. Children move within their group.",
  ),
  setTheme: command(
    {
      type: Type.Literal("setTheme"),
      masterId: Type.Optional(Id),
      name: Type.Optional(Type.String()),
      colors: Type.Optional(Type.Partial(Theme.properties.colors, { additionalProperties: false })),
      fonts: Type.Optional(themeFonts),
    },
    "Update the specified palette or font entries. Use six uppercase hex digits for colors. Omit masterId for the deck theme or specify a master with its own theme.",
  ),
  addTextBox: command(
    {
      type: Type.Literal("addTextBox"),
      ...destination,
      text: Type.Optional(Type.String()),
      autofit: Type.Optional(Type.Union([Type.Literal("none"), Type.Literal("resizeShape"), Type.Literal("shrinkText")])),
    },
    "Add a text box with a fixed rect in points. Text wraps and newlines separate paragraphs. Use autofit resizeShape for an unwrapped label sized to its text, or shrinkText to fit text inside the rect.",
  ),
  addShape: command({ type: Type.Literal("addShape"), ...destination, geometry: ShapeElement.properties.geometry }, "Add a basic shape."),
  addTable: command(
    {
      type: Type.Literal("addTable"),
      ...destination,
      rect: Type.Omit(Rect, ["rotation"], { additionalProperties: false, description: "Position and size in points" }),
      ...tableContentProperties,
    },
    "Create a native table for data organized in rows and columns. Supply a rectangular values array of strings, numbers, or nulls, or specify rows and columns. columnWidths, fontSize, and insets use points. Presets are plain, header, and banded. The last two have one header row. Use columnStyles for data-column alignment and comma grouping at creation. Cell IDs use <tableId>.r<row>c<column>, indexed from zero.",
  ),
  addImage: command(
    { type: Type.Literal("addImage"), ...destination, assetId: Id, mode: Type.Optional(mode) },
    "Place a registered image. contain fits the entire image (default). cover center-crops to fill the frame.",
  ),
  fitImage: command(
    { type: Type.Literal("fitImage"), elementId: Id, mode },
    "Fit an existing image to a frame while preserving its aspect ratio.",
  ),
  mergeTableCells: command(
    { type: Type.Literal("mergeTableCells"), elementId: Id, range },
    "Merge a rectangular range of cells. Include existing merged cells in full.",
  ),
  splitTableCell: command(
    { type: Type.Literal("splitTableCell"), elementId: Id, cellId: Id },
    "Split a merged cell and keep its text in the top-left cell.",
  ),
  insertTableColumn: command(
    {
      type: Type.Literal("insertTableColumn"),
      elementId: Id,
      index: Type.Optional(
        Type.Integer({ minimum: 0, description: "Zero-based insertion index. Defaults to the right edge. Use 0 for the left edge." }),
      ),
      width: Type.Optional(
        Type.Number({
          minimum: 0.01,
          maximum: 100000,
          description:
            "New column width in points. By default divide the table width by the new column count. With preserveWidth:false, use the adjacent column width.",
        }),
      ),
      preserveWidth: Type.Optional(
        Type.Boolean({
          description:
            "Preserve the total table width (default true). Pass width and values in the same insertTableColumn edit. Set false to grow the table by the new column width.",
        }),
      ),
      values: Type.Optional(
        Type.Array(Type.Union([Type.String(), Type.Number(), Type.Null()]), {
          description:
            "Values for the new column from top to bottom, including any header. Use null for blanks or positions covered by merged cells.",
        }),
      ),
    },
    "Add a column with its position, width, and values. Each new cell inherits header or band fills, borders, font size, and wrapping from its row. Preserve the requested widths and styles even if the text wraps.",
  ),
  insertTableRow: command(
    {
      type: Type.Literal("insertTableRow"),
      elementId: Id,
      index: Type.Optional(Type.Integer({ minimum: 0, description: "Zero-based row index. Defaults to the end." })),
      height: Type.Optional(
        Type.Number({ minimum: 0, maximum: 100000, description: "Row height in points. Defaults to the adjacent row height." }),
      ),
      values: Type.Optional(
        Type.Array(Type.Union([Type.String(), Type.Number(), Type.Null()]), {
          description: "Values for the new row from left to right. Use null for blanks or merged cells.",
        }),
      ),
    },
    "Add a table row and its values. Cells inherit borders, fill, font size, and alignment from adjacent cells in the same column. New cell IDs are automatic.",
  ),
  changeTableAxis: command(
    {
      type: Type.Literal("changeTableAxis"),
      elementId: Id,
      axis,
      index,
      action: Type.Union([Type.Literal("insert"), Type.Literal("delete")]),
      sizePt: Type.Optional(sizePt),
    },
    "Insert or delete rows or columns. index is zero-based. For insertion, sizePt is the row height or column width in points.",
  ),
  resizeTableAxis: command(
    { type: Type.Literal("resizeTableAxis"), elementId: Id, axis, index, sizePt },
    "Set the specified row height or column width in points.",
  ),
  distributeTableAxis: command(
    { type: Type.Literal("distributeTableAxis"), elementId: Id, axis, start: Type.Optional(index), count: Type.Optional(count) },
    "Distribute row heights or column widths evenly over the specified range. Defaults to the whole table.",
  ),
  pasteTableTsv: command(
    { type: Type.Literal("pasteTableTsv"), elementId: Id, row: index, column: index, text: Type.String() },
    "Paste tab- and newline-separated values into a table. The paste must fit without splitting a merged cell.",
  ),
  setTableCellProps: command(
    {
      type: Type.Literal("setTableCellProps"),
      elementId: Id,
      cellId: Id,
      props: TableCellInput,
    },
    "Set cell fill, borders, verticalAlign, and insets in points. Use setTextStyle for text color or size and setParagraphStyle for horizontal alignment.",
  ),
  setTextStyle: command(
    { type: Type.Literal("setTextStyle"), target, style: TextStyleInput },
    "Set character formatting in a shape or table cell. Omit the range to format all text, including empty paragraphs.",
  ),
  setParagraphStyle: command(
    {
      type: Type.Literal("setParagraphStyle"),
      target: Type.Union([target, Type.Object({ elementId: Id, cellRange: range }, { additionalProperties: false })]),
      props: ParagraphStyleInput,
    },
    "Set paragraph formatting in a shape or table cell. For a rectangular table selection use target.elementId and target.cellRange {row,column,rowSpan,columnSpan}, indexed from zero. All paragraphs in those cells are formatted.",
  ),
};
export type Command = Static<(typeof COMMANDS)[keyof typeof COMMANDS]>;

export const ReadDeckInput = Type.Object(
  {
    includeDesigns: Type.Optional(
      Type.Boolean({ description: "Include all masters and masterLayouts. Request these before updating a master or layout." }),
    ),
    includePt: Type.Optional(
      Type.Boolean({
        description:
          "Include a point-based editing view of all slide elements, omitting table cells. With includeElements, slides becomes an index.",
      }),
    ),
    includeFonts: Type.Optional(Type.Boolean({ description: "Include selectable fonts in fontCatalog." })),
    includePalette: Type.Optional(
      Type.Boolean({
        description:
          "Include theme tint and shade variants (80/60/40% lighter and 25/50% darker) and RGB values in themes. Each color can be passed directly to color, fill, or line.color.",
      }),
    ),
    includeElements: Type.Optional(
      Type.Boolean({ description: "Include element IDs, positions and sizes in points, and opening text in the index." }),
    ),
    elementId: Type.Optional(Id),
    elementIds: Type.Optional(
      Type.Array(Id, {
        minItems: 1,
        maxItems: 50,
        uniqueItems: true,
        description: "Read multiple elements in one call across slides, including full table cells and custom element values.",
      }),
    ),
    proposalId: Type.Optional({
      ...Id,
      description:
        "Read a proposal. Pending proposals are rebased on the current version. An accepted proposal returns the deck immediately after acceptance with status accepted. Superseded IDs follow the latest replacement and report followedFrom.",
    }),
    slideId: Type.Optional(
      Type.String({
        description: "Return the slide elements, text, table cells, and custom element data in the same point units used when editing.",
      }),
    ),
    includeModel: Type.Optional(
      Type.Boolean({
        description:
          "With slideId, elementId, or elementIds, include the full schema representation with EMU, hundredths of a point, and formatting. Use this for low-level operations. elementIds already returns table and chart values.",
      }),
    ),
  },
  { additionalProperties: false },
);

/**
 * Operations that hosts add on an agent's behalf and do not advertise. Images are registered by propose_image or addContent
 * with a path, and propose_edits accepts insertAsset only for an image that the host has already imported.
 */
export const HOST_ONLY_EDITS: readonly string[] = ["insertAsset"];
/** The edit types that propose_edits advertises: every command, then every operation except those only hosts add. */
export const ADVERTISED_EDITS: readonly string[] = [
  ...Object.keys(COMMANDS),
  ...Operation.anyOf.map((op) => op.properties.type.const as string),
].filter((type) => !HOST_ONLY_EDITS.includes(type));

// The definition lists the edits, and get_edit_schema returns the arguments and examples of each. Each edit is checked
// against its own schema when it runs, which explains a wrong edit better than a check of the whole list.
export const ProposeEditsInput = Type.Object(
  {
    baseVersion: Type.Integer({ minimum: 0, description: "Version returned by read_deck" }),
    proposalId: Type.Optional(Id),
    label: Type.String({ description: "Short description of the proposal for the reviewer" }),
    request: Type.Optional(Type.String({ description: "The user's request in their own words, shown with the proposal." })),
    summary: Type.Optional(Type.String({ description: "Why these edits answer the request, for the reviewer." })),
    after: Type.Optional({
      ...Id,
      description:
        "The last pending proposal of an earlier request's chain, which this one builds on. Its edits come first, so the review shows both and accepting this one accepts both. Within one request, revise with proposalId instead.",
    }),
    edits: Type.Optional(
      Type.Array(Type.Unknown(), {
        minItems: 1,
        description:
          "Edits to apply in order. Put type and its arguments in the same object. Call get_edit_schema({}) to list operations, then pass type for arguments and examples. With variants, these apply before each variant's own.",
      }),
    ),
    variants: Type.Optional(
      Type.Array(
        Type.Object(
          { label: Type.String({ minLength: 1 }), edits: Type.Array(Type.Unknown(), { minItems: 1 }) },
          { additionalProperties: false },
        ),
        {
          minItems: 1,
          description:
            "Alternatives for the same request; the user accepts exactly one. A revision sends one for each alternative that still applies, in order.",
        },
      ),
    ),
  },
  { additionalProperties: false },
);

export const WithdrawProposalInput = Type.Object(
  {
    proposalId: Id,
    reason: Type.Optional(Type.String({ description: "Why you withdrew it, shown to the user." })),
  },
  { additionalProperties: false },
);

export const GetExtensionsInput = Type.Object({}, { additionalProperties: false });

export const ProposeExtensionInput = Type.Object(
  {
    baseVersion: Type.Integer({ minimum: 0 }),
    proposalId: Type.Optional({
      ...Id,
      description: "Supply proposalId to add the command's changes to a pending proposal as a revision. Use the latest baseVersion.",
    }),
    command: Type.String(),
    arguments: Type.Unknown(),
    label: Type.String(),
  },
  { additionalProperties: false },
);

export const GetEditSchemaInput = Type.Object(
  {
    type: Type.Optional(
      Type.String({ minLength: 1, description: "Edit type from the catalog. Returns JSON Schema and a minimal example." }),
    ),
    extension: Type.Optional(Type.String({ minLength: 1, description: "Extension ID for the custom element to create, e.g. ptica.chart" })),
    command: Type.Optional(
      Type.String({ minLength: 1, description: "Registered extension command name. Supply this alone, without type or extension." }),
    ),
    query: Type.Optional(
      Type.String({
        minLength: 1,
        maxLength: 200,
        description: "Describe the change, or supply an exact edit name for an example without the full schema.",
      }),
    ),
  },
  { additionalProperties: false },
);

/**
 * よく使い、型が小さい操作は広告に型ごと載せる。名前だけにすると、毎回get_edit_schemaを引いて
 * 会話が長くなり、かえって入力が増える（局所編集の評価で確認）。その他は名前だけを列挙する。
 */
const INLINE_TYPES = [
  "setPlainText",
  "replaceAllText",
  "deleteElement",
  "moveBy",
  "align",
  "duplicateSlide",
  "addSlide",
  "fitText",
  "insertTableColumn",
  "insertTableRow",
  "changeTableAxis",
  "resizeTableAxis",
  "pasteTableTsv",
];
const editSchema = (type: string) => {
  const schema = (COMMANDS as Record<string, TSchema>)[type] ?? Operation.anyOf.find((s) => s.properties.type.const === type);
  if (!schema) throw new OperationError("unknown-command", `Unknown advertised operation: ${type}`);
  const { $schema: _, ...rest } = jsonSchemaOf(schema) as Record<string, unknown>;
  // 共有定義への参照は広告の中で解決できないので、参照を含む操作は載せない。
  if (JSON.stringify(rest).includes("$ref"))
    throw new OperationError("invalid-schema", `Advertised operations must have self-contained schemas: ${type}`);
  return rest;
};
let advertised: Record<string, unknown> | undefined;
function proposeEditsAdvertised() {
  if (advertised) return advertised;
  const base = jsonSchemaOf(ProposeEditsInput) as { properties: Record<string, Record<string, unknown>> } & Record<string, unknown>;
  advertised = compactSchema({
    ...base,
    properties: {
      ...base.properties,
      edits: {
        ...base.properties.edits,
        items: {
          anyOf: [
            ...INLINE_TYPES.map(editSchema),
            {
              type: "object",
              required: ["type"],
              properties: { type: { type: "string", enum: ADVERTISED_EDITS.filter((t) => !INLINE_TYPES.includes(t)) } },
            },
          ],
        },
      },
      // Each alternative takes the same edits. Listing them again would double the largest part of the advertisement,
      // so the item names the list above, and each edit is checked against its own schema when it runs.
      variants: {
        ...base.properties.variants,
        items: {
          ...(base.properties.variants!.items as { properties: Record<string, Record<string, unknown>> }),
          properties: {
            ...(base.properties.variants!.items as { properties: Record<string, Record<string, unknown>> }).properties,
            edits: {
              ...(base.properties.variants!.items as { properties: Record<string, Record<string, unknown>> }).properties.edits,
              items: { type: "object", required: ["type"], properties: { type: { type: "string", description: "As in edits" } } },
            },
          },
        },
      },
    },
  });
  return advertised;
}

export interface ToolDefinition {
  name: string;
  description: string;
  input_schema: Record<string, unknown>;
}

let cached: ToolDefinition[] | undefined;

export function toolDefinitions(extensions?: ExtensionRegistry): ToolDefinition[] {
  cached ??= [
    {
      name: "read_deck",
      description:
        "Read the deck. The default overview includes slide IDs, opening text, element counts, registered image assets, and the current version. Use slideId for one slide or elementIds for selected elements. Pass the version as baseVersion to propose_edits. " +
        "Proposal, render, inspection, and list_documents responses also include the version. " +
        "The point-based summary omits default values: bold=false, align=left, verticalAlign=top, zero insets, wrap=true, autofit=none, spaceBefore=0, spaceAfter=0, no fill or line, and the body font theme. " +
        "Table cellStyle contains formatting shared by all cells. " +
        "Specify proposalId to read a pending proposal. Position, dimensions, and font sizes use points. Rotation uses degrees. themes lists deck and master palettes and fonts, and slides[].theme identifies the active theme. includePalette:true includes tint, shade, and RGB values. Use a theme color such as accent1 or a palette color to follow the master. Combine includePt and includeDesigns for master and layout elements in pt.designs. " +
        "includeFonts adds selectable latin and eastAsian font families in fontCatalog. fontIssues lists fonts that may be substituted when opening the deck because they are outside the catalog or a standard PowerPoint installation. " +
        "proposals lists each pending proposal with its status, variants (alternative labels), after, overlapsWith and, when it needs rebuilding, its cause and the conflicts to rebuild. outcomes reports the user's decisions on closed proposals, newest first. Act on them: follow the comment, never propose declinedUnits again, and do not redo a proposal that needs rebuilding because the user accepted another one.",
      input_schema: jsonSchemaOf(ReadDeckInput),
    },
    {
      name: "propose_edits",
      description:
        "Propose edits for human review. Edits take effect when the user accepts the diff. " +
        "If another edit changed the same content, read the latest version and submit a new proposal. " +
        "Use setPlainText to replace an entire text body or replaceAllText for targeted words and numbers, optionally scoped by slideId, elementId, or cellId. Use moveBy, align, and distribute for positioning. " +
        "Use insertTableRow or insertTableColumn to add cells and their values together. insertTableColumn preserves the table width by default (preserveWidth:true). Use addTable, mergeTableCells, and changeTableAxis to create tables, merge cells, and remove rows or columns. " +
        "To rename only the duplicate, pass the original title element ID and new text in duplicateSlide.title. " +
        "Place an image with addContent of type image. Supply assetId or, on supported hosts, a workspace path to import it in the proposal. crop uses original image pixels and preserves aspect ratio. Direct image registration with insertAsset is unavailable. " +
        `Annotate an image with annotateImage: ${JSON.stringify(annotationExample)}. Use the slide image element ID from read_deck and a region in original pixels. The outline and connector track the image. Optional label.x, y, width, and fontSize use points. ` +
        "Use setTextStyle and setParagraphStyle for formatting. " +
        "Choose a unique ID for each new element. " +
        "For an example and required fields, pass the edit name as get_edit_schema.query. Pass type for full input constraints. For composeSlide, use slideId to fill a blank slide or add withinPlaceholder (e.g. body) to compose inside an existing template slot. To keep a template title, addSlide with placeholders.title first. Use id for a new free-layout slide. Combine rows, columns, grid, or absolute containers. Use addContent to place elements on an existing slide in points. " +
        "Use paragraphs instead of text for per-paragraph font sizes, e.g. [{text,fontSize}]. For absolute coordinates relative to the slide origin, set root padding:0. " +
        'composeSlide and addContent support custom elements such as charts through type:"custom", extension, and input. See creatable in get_edit_schema, then pass the listed arguments for details. ' +
        "Use updateContent with the same point units, fontSize, and color as creation. For custom elements it updates frame and supported rotation. Read custom.data with read_deck and pass the edited full value to setCustomData to change chart data or style. composeSlide retains its layout structure. Use updateLayout with a container path to edit gap, padding, widths, columns, or child references. Use reflowSlide to remeasure. " +
        "Use addDesignContent, updateDesignContent, and removeDesignElement for master or layout elements in points. Set placeholder for placeholders. " +
        "Use point-based operations for creation, movement, dimensions, and font sizes. Percentages use %. Use the exact field names from the schema, e.g. x, y, width, height, fontSize. Low-level operations such as setElementProps and formatText use EMU and hundredths of a point. " +
        "Keep one proposal per request: revise it with proposalId, which appends the edits you send to it, so send only the additional changes on the latest baseVersion and follow the returned ID. " +
        "Start a new proposal for a new request, offer alternatives with variants, and build on another request's pending proposal with after. " +
        "revisionChanges identifies objects touched by these edits; changes covers the entire proposal.",
      input_schema: proposeEditsAdvertised(),
    },
    {
      name: "withdraw_proposal",
      description:
        "Withdraw a pending proposal you created, with the reason the user sees, when it no longer fits the request or no longer applies. Proposals built on it close with it.",
      input_schema: jsonSchemaOf(WithdrawProposalInput),
    },
    {
      name: "get_edit_schema",
      description:
        "List available edits, custom element types, and extension commands. For a compact example with required fields, pass the exact edit name as query. A natural-language query finds relevant examples. Pass type, extension, or command for the full schema. Read-only. ",
      input_schema: jsonSchemaOf(GetEditSchemaInput),
    },
  ];
  if (!extensions) return cached;
  const commands = extensions.commands();
  if (!commands.length && !extensions.capabilities().length) return cached;
  const chartHint = nativeChartCreation(extensions)
    ? `Native editable chart example, with position and size in points: ${JSON.stringify(nativeChartExample)}.`
    : "";
  const definitions: ToolDefinition[] = [
    ...cached.map((tool) => (tool.name === "propose_edits" && chartHint ? { ...tool, description: tool.description + chartHint } : tool)),
    {
      name: "get_extensions",
      description:
        "List registered extension versions, creatable custom elements with schemas and default aspect ratios, and registered command argument schemas.",
      input_schema: plainSchema(GetExtensionsInput),
    },
  ];
  if (commands.length) {
    const schema = plainSchema(ProposeExtensionInput) as { properties: Record<string, unknown> };
    definitions.push({
      name: "propose_extension",
      description:
        "Propose a change through a registered command. The deck changes on acceptance. Get the argument schema with get_extensions. Add new custom elements with addContent or composeSlide in propose_edits.",
      input_schema: { ...schema, properties: { ...schema.properties, command: { type: "string", enum: commands.map((c) => c.name) } } },
    });
  }
  return definitions;
}

/** A TypeBox schema that uses no document types is JSON Schema already. This drops its internal markers. */
const plainSchema = (schema: TSchema): Record<string, unknown> => JSON.parse(JSON.stringify(schema));
