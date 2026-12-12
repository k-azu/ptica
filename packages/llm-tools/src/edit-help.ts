import {
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type ExtensionRegistry,
  jsonSchemaOf,
  type Operation as Op,
} from "@ptica/core/engine";
import { Operation } from "@ptica/core/operations";
import type { ModelValidation } from "@ptica/core/validation";
import type { TSchema } from "typebox";
import { COMMANDS, type Command, HOST_ONLY_EDITS } from "./definitions.ts";
import { annotationExample, nativeChartCreation, nativeChartExample } from "./edit-examples.ts";
import { cellAlignment, editPurpose, hasEditAction, sideBySideLayout } from "./edit-intent.ts";
import { rankEdits } from "./edit-search.ts";
import { addCustomContentSchema } from "./layout.ts";
import { compactSchema } from "./schema-compact.ts";

const frame = createFrame(609600, 609600, 5486400, 914400);
const rect = { x: 48, y: 48, width: 432, height: 72 };
const target = { elementId: "body" };
/** 例も実行入力と同じ型で保ち、全例を公開スキーマで検査する。IDは文書に合わせて置き換える。 */
const examples: { [K in (Command | Op)["type"]]: Extract<Command | Op, { type: K }> } = {
  addSection: { type: "addSection", id: "section", name: "Body", slideId: "slide-1" },
  renameSection: { type: "renameSection", sectionId: "section", name: "Summary" },
  removeSection: { type: "removeSection", sectionId: "section" },
  deleteSection: { type: "deleteSection", sectionId: "section" },
  moveSection: { type: "moveSection", sectionId: "section", index: 0 },
  upsertSlideMaster: {
    type: "upsertSlideMaster",
    master: { id: "master", name: "Standard", background: { kind: "solid", color: { kind: "theme", value: "lt1" } }, elements: [] },
  },
  upsertMasterLayout: {
    type: "upsertMasterLayout",
    layout: {
      id: "layout",
      masterId: "master",
      name: "Blank",
      background: { kind: "solid", color: { kind: "theme", value: "lt1" } },
      elements: [],
    },
  },
  addDesignContent: {
    type: "addDesignContent",
    designId: "layout",
    placeholder: "title",
    content: { type: "text", id: "layout.title", text: "", x: 48, y: 40, width: 624, height: 60, style: "title" },
  },
  updateDesignContent: { type: "updateDesignContent", designId: "layout", elementId: "layout.title", y: 48, fontSize: 36 },
  removeDesignElement: { type: "removeDesignElement", designId: "layout", elementId: "layout.title" },
  createMasterLayout: { type: "createMasterLayout", masterId: "master", id: "layout", name: "Body" },
  applyMasterLayout: { type: "applyMasterLayout", slideId: "slide-1", layoutId: "layout" },
  resetMasterLayout: { type: "resetMasterLayout", slideId: "slide-1" },
  deleteMasterLayout: { type: "deleteMasterLayout", layoutId: "layout" },
  deleteSlideMaster: { type: "deleteSlideMaster", masterId: "master" },
  setPageNumbering: { type: "setPageNumbering", enabled: true, start: 0, hideFirst: true },
  replaceAllText: { type: "replaceAllText", query: "Former company", replacement: "New company" },
  setHeaderFooter: {
    type: "setHeaderFooter",
    settings: { footer: { enabled: true, text: "Confidential" }, date: { enabled: true, mode: "fixed", text: "November 2026" } },
  },
  setSlideHeaderFooter: { type: "setSlideHeaderFooter", slideId: "slide-1", kind: "footer", visible: false },
  setSlideNumberVisibility: { type: "setSlideNumberVisibility", slideId: "slide-1", visible: false },
  composeSlide: {
    type: "composeSlide",
    id: "new-slide",
    layout: {
      type: "rows",
      children: [
        { type: "text", id: "heading", style: "title", text: "Comparison", color: { kind: "theme", value: "accent1" } },
        {
          type: "columns",
          widths: [2, 1],
          children: [
            {
              type: "shape",
              id: "left",
              height: 90,
              geometry: "roundRect",
              fill: "accent1",
              paragraphs: [
                { text: "Count", fontSize: 16 },
                { text: "42 cases", fontSize: 30, bold: true },
              ],
            },
            { type: "text", id: "right", text: "Details" },
          ],
        },
      ],
    },
  },
  addContent: {
    type: "addContent",
    slideId: "slide-1",
    content: { type: "text", id: "body", x: 48, y: 100, width: 400, text: "Body", fontSize: 20 },
  },
  updateLayout: { type: "updateLayout", slideId: "slide-1", path: [1], gap: 32, widths: [2, 1] },
  reflowSlide: { type: "reflowSlide", slideId: "slide-1" },
  fitText: { type: "fitText", slideId: "slide-1", elementIds: ["subtitle"] },
  updateContent: {
    type: "updateContent",
    elementId: "body",
    text: "Additional text",
    verticalAlign: "middle",
    insets: { top: 0, right: 0, bottom: 0, left: 0 },
    fontSize: 20,
    color: "accent1",
    fontFamily: { kind: "theme", value: "minor" },
    fill: {
      kind: "theme",
      value: "accent1",
      transforms: [
        { kind: "lumMod", value: 20000 },
        { kind: "lumOff", value: 80000 },
      ],
    },
  },
  setSpeakerNotes: { type: "setSpeakerNotes", slideId: "slide-1", text: "Speaker notes" },
  setPlainText: { type: "setPlainText", elementId: "body", text: "Updated text" },
  moveBy: { type: "moveBy", elementIds: ["body"], dxPt: 10, dyPt: 0 },
  align: { type: "align", elementIds: ["body", "image"], edge: "left" },
  distribute: { type: "distribute", elementIds: ["a", "b", "c"], axis: "horizontal" },
  groupElements: { type: "groupElements", elementIds: ["a", "b"], id: "group" },
  ungroupElements: { type: "ungroupElements", elementIds: ["group"] },
  applyTablePreset: { type: "applyTablePreset", elementId: "table", preset: "header" },
  addConnector: { type: "addConnector", id: "arrow", startId: "a", endId: "b" },
  annotateImage: annotationExample,
  addSlide: { type: "addSlide", id: "new-slide" },
  duplicateSlide: { type: "duplicateSlide", slideId: "slide-1", id: "slide-1-copy" },
  reorderElements: { type: "reorderElements", elementIds: ["shape"], order: "back" },
  setTheme: { type: "setTheme", colors: { accent1: "1F6FEB" }, fonts: { minor: { eastAsian: "游明朝" } } },
  addStandardMaster: { type: "addStandardMaster", id: "standard", name: "Standard master" },
  setDefaultMasterLayout: { type: "setDefaultMasterLayout", layoutId: "layout" },
  addTextBox: { type: "addTextBox", slideId: "slide-1", id: "body", rect, text: "Body" },
  addShape: { type: "addShape", slideId: "slide-1", id: "shape", rect, geometry: "rect" },
  addTable: {
    type: "addTable",
    slideId: "slide-1",
    id: "table",
    rect: { x: 48, y: 120, width: 624, height: 160 },
    values: [
      ["Process", "Responses", "Average", "Reduction"],
      ["Identify the problem", 1240, "52.5 to 37.5 minutes", "28.6%"],
    ],
    columnWidths: [160, 64, 280, 120],
    columnStyles: [null, { align: "right", groupThousands: true }, null, null],
    preset: "header",
    fontSize: 17,
    verticalAlign: "middle",
    insets: { top: 4, right: 8, bottom: 4, left: 8 },
  },
  addImage: { type: "addImage", slideId: "slide-1", id: "image", rect, assetId: "photo" },
  fitImage: { type: "fitImage", elementId: "image", mode: "contain" },
  mergeTableCells: { type: "mergeTableCells", elementId: "table", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } },
  splitTableCell: { type: "splitTableCell", elementId: "table", cellId: "table.r0c0" },
  setCustomFallback: { type: "setCustomFallback", elementId: "custom", fallback: null, assetId: null },
  setMetadata: {
    type: "setMetadata",
    target: { kind: "element", elementId: "body" },
    metadata: { "com.example.app": { recordId: "record-1" } },
  },
  setCustomData: { type: "setCustomData", elementId: "custom", dataVersion: 1, data: {} },
  insertTableAxis: {
    type: "insertTableAxis",
    elementId: "table",
    axis: "row",
    axisId: "new-row",
    beforeId: null,
    size: 457200,
    cellIds: ["new-cell-1", "new-cell-2", "new-cell-3"],
  },
  deleteTableAxis: { type: "deleteTableAxis", elementId: "table", axis: "row", axisId: "row-id" },
  setTableAxisSize: { type: "setTableAxisSize", elementId: "table", axis: "row", axisId: "row-id", size: 457200 },
  insertTableColumn: {
    type: "insertTableColumn",
    elementId: "table",
    width: 80,
    preserveWidth: true,
    values: ["Notes", "Reviewed", "Needs review"],
  },
  insertTableRow: { type: "insertTableRow", elementId: "table", values: ["Sales", 12, 20] },
  changeTableAxis: { type: "changeTableAxis", elementId: "table", axis: "row", index: 1, action: "insert" },
  resizeTableAxis: { type: "resizeTableAxis", elementId: "table", axis: "row", index: 0, sizePt: 36 },
  distributeTableAxis: { type: "distributeTableAxis", elementId: "table", axis: "column" },
  pasteTableTsv: { type: "pasteTableTsv", elementId: "table", row: 0, column: 0, text: "Item\tDescription\nA\tDetails" },
  setTableCellProps: {
    type: "setTableCellProps",
    elementId: "table",
    cellId: "table.r0c0",
    props: { fill: { kind: "solid", color: { kind: "rgb", value: "EEEEEE" } } },
  },
  setTextStyle: { type: "setTextStyle", target, style: { fontSize: 24 } },
  setParagraphStyle: { type: "setParagraphStyle", target, props: { align: "center" } },
  insertSlide: { type: "insertSlide", index: 0, slide: createSlide("new-slide") },
  deleteSlide: { type: "deleteSlide", slideId: "slide-1" },
  moveSlide: { type: "moveSlide", slideId: "slide-1", index: 0 },
  setSlideProps: { type: "setSlideProps", slideId: "slide-1", props: { notes: "Speaker notes" } },
  insertElement: {
    type: "insertElement",
    slideId: "slide-1",
    parentId: null,
    index: 0,
    element: createTextBox("body", frame, createTextBody([])),
  },
  deleteElement: { type: "deleteElement", elementId: "body" },
  moveElement: { type: "moveElement", elementId: "body", slideId: "slide-1", parentId: null, index: 0 },
  setElementProps: { type: "setElementProps", elementId: "body", props: { frame } },
  replaceText: { type: "replaceText", elementId: "body", from: 0, to: 0, paragraphs: [createParagraph([createTextRun("Body")])] },
  formatText: { type: "formatText", elementId: "body", from: 0, to: 2, style: { bold: true } },
  setParagraphProps: { type: "setParagraphProps", elementId: "body", index: 0, props: { align: "left" } },
  setTextBodyProps: { type: "setTextBodyProps", elementId: "body", props: { anchor: "top" } },
  setDeckProps: { type: "setDeckProps", props: { slideSize: { cx: 12192000, cy: 6858000 } } },
  insertAsset: {
    type: "insertAsset",
    index: 0,
    asset: { id: "photo", kind: "image", mimeType: "image/png", uri: "asset:photo", pixelWidth: 800, pixelHeight: 600 },
  },
  deleteAsset: { type: "deleteAsset", assetId: "photo" },
};
const entries = [
  ...Object.entries(COMMANDS).map(([type, schema]) => ({ type, schema, kind: "command" })),
  ...Operation.anyOf.map((schema) => ({ type: schema.properties.type.const, schema, kind: "operation" })),
];
// スキーマに操作全体の説明がないときは、一覧向けの用途を補う。
const summaries: Partial<Record<keyof typeof examples, string>> = {
  addContent: "Place text, shapes, images, SVG, or custom elements on an existing slide. Position and size use points.",
  reflowSlide: "Remeasure and arrange the elements of a structured slide.",
  updateContent: "Update position and size in points, rotation in degrees, text, color, stroke, or the visible image region.",
  setMetadata: "Set or delete individual metadata keys on a deck, slide, or element.",
  setCustomFallback: "Update a fallback representation or image for hosts that cannot display a custom element.",
  setCustomData:
    "Change an existing custom element such as a chart. Read custom.data, edit the necessary values, and pass the complete updated value.",
  insertTableAxis: "Insert an empty table row or column. Use insertTableColumn or insertTableRow to include size and values.",
  deleteTableAxis: "Delete a table row or column by ID.",
  setTableAxisSize: "Set row height or column width by ID in EMU.",
  insertSlide: "Insert a complete slide model at the specified position. Use addSlide for a blank slide.",
  deleteSlide: "Delete the specified slide.",
  moveSlide: "Move a slide to the specified page position.",
  setSlideProps: "Set slide properties such as the background. Use setSpeakerNotes for speaker notes.",
  insertElement: "Insert an element model at a position in a slide or group.",
  deleteElement: "Delete the specified slide element.",
  moveElement: "Move an element to another slide, group, or stacking position. Use moveBy to change coordinates.",
  setElementProps: "Set element properties such as position, size, geometry, and appearance. Lengths use EMU.",
  replaceText: "Replace characters in a paragraph range using UTF-16 offsets.",
  formatText: "Change character formatting over a text range.",
  setParagraphProps: "Change paragraph alignment, spacing, or bullets.",
  setTextBodyProps: "Change text frame properties such as vertical alignment or wrapping.",
  setDeckProps: "Change deck properties such as slide size.",
  insertAsset: "Register a host-imported image asset. Use addContent of type image to import and place an image.",
  deleteAsset: "Remove an asset from the deck.",
};
// The catalog and searches leave out operations only hosts add. A request for one by its exact name still describes it.
const listed = entries.filter((entry) => !HOST_ONLY_EDITS.includes(entry.type));
const description = ({ type, schema }: (typeof entries)[number]) =>
  "description" in schema && typeof schema.description === "string" ? schema.description : summaries[type as keyof typeof examples];

// 一覧には専用の説明を補う。queryの部分一致は従来のスキーマ説明を使う。
const searchDescription = ({ schema, kind }: (typeof entries)[number]) =>
  "description" in schema && typeof schema.description === "string"
    ? schema.description
    : kind === "command"
      ? "Editing commands"
      : "Low-level operations";

type EditExample = Command | Op;
type EditMatch = { type: EditExample["type"]; description: string; required: string[]; example: EditExample; extension?: string };
const normalize = (text: string) => text.normalize("NFKC").toLowerCase().replace(/\s+/gu, "");
const fields = (schema: { required?: unknown }, prefix = ""): string[] =>
  Array.isArray(schema.required) ? schema.required.map((field: string) => prefix + field) : [];

function editMatch(example: EditExample, summary?: string): EditMatch {
  const entry = entries.find((entry) => entry.type === example.type)!;
  return { type: example.type, description: summary ?? searchDescription(entry), required: fields(entry.schema), example };
}

function ranked(query: string): EditMatch[] {
  return rankEdits(
    query,
    listed.map((entry) => ({ type: entry.type, kind: entry.kind, description: searchDescription(entry) })),
  ).map((type) => editMatch(examples[type as keyof typeof examples]));
}

function chartMatch(extensions: ExtensionRegistry): EditMatch | undefined {
  const create = nativeChartCreation(extensions);
  if (!create) return undefined;
  const inputSchema = create.schema as TSchema & { properties?: { series?: { items?: { required?: unknown } } } };
  const match = editMatch(
    nativeChartExample,
    "Create a native editable PowerPoint chart with an addContent custom element. Positions and sizes use points.",
  );
  match.required.push(
    "content.type",
    "content.id",
    "content.extension",
    "content.width",
    "content.input",
    ...fields(create.schema, "content.input."),
    ...fields(inputSchema.properties?.series?.items ?? {}, "content.input.series[]."),
  );
  if (create.aspectRatio === undefined) match.required.push("content.height");
  return { ...match, extension: nativeChartExample.content.extension };
}

function columnMatch() {
  const example = { ...examples.changeTableAxis, axis: "column" } as const;
  return {
    ...editMatch(
      example,
      "Insert a table column. index is zero-based. Use the current column count to append. New cells inherit formatting from nearby cells in the same row.",
    ),
    workflow: {
      description:
        "As an alternative to insertTableColumn, these individual edits add an 80-point column to a single-column 160-point table. Separate values by newlines. index and column are zero-based. sizePt uses points.",
      edits: [
        { ...examples.resizeTableAxis, axis: "column", sizePt: 80 },
        { ...example, sizePt: 80 },
        { ...examples.pasteTableTsv, column: example.index, text: "Notes\nReviewed\nNeeds review" },
      ] satisfies Command[],
    },
  };
}

function annotationMatch() {
  const match = editMatch(
    examples.annotateImage,
    "Outline an image region and add a caption. region uses original image pixels. imageId identifies the image element on the slide.",
  );
  match.required.push(...fields(COMMANDS.annotateImage.properties.region, "region."));
  return match;
}

/** 独自要素の作り直しを避けるため、既存の内容を変える手順を示す。 */
function customDataMatch(): EditMatch {
  return editMatch(
    examples.setCustomData,
    "Change an existing custom element's type, data, or style. Read custom.data and dataVersion by elementId with read_deck, adding includeModel:true if data was omitted. Pass the full updated data. The element retains its ID and position.",
  );
}
const TOPIC_BREAK = /[。、，,;；/／\n]|\band then\b/iu;
const CHART_KIND_TARGET =
  /(?:を|から)(?:折れ線|(?:縦|横|積み上げ)?棒|円|ドーナツ|面|散布図?|レーダー|バブル)(?:グラフ|チャート)?[にへ]|\bto\s+(?:an?\s+)?(?:bar|line|pie|doughnut|area|scatter|radar|bubble)\b/iu;

function queryTopics(query: string): string[] {
  return query
    .normalize("NFKC")
    .replace(/\([^()]*\)/gu, " ")
    .split(TOPIC_BREAK)
    .map((part) => part.trim())
    .filter(Boolean);
}

function customEdit(query: string): boolean {
  // 「編集できる」は作るグラフの性質を表すだけなので、用途の判断から外す。
  const request = query.replace(/編集(?:でき|可能)[るな]?/gu, "");
  return queryTopics(request).some((part) => {
    const text = normalize(part);
    return (
      /(?:グラフ|チャート|chart|独自要素|カスタム要素)/u.test(text) &&
      !/(?:フローチャート|flowchart|追加|作成|作[るりっ]|入れ|描[くき]|add|create)/u.test(text) &&
      (CHART_KIND_TARGET.test(part) ||
        /(?:変更|変え|更新|編集|修正|書き換え|並べ替え|差し替え|種類|データ|値|系列|順|update|change|edit|data)/u.test(text))
    );
  });
}

type PurposeHelp = { matches: EditMatch[]; message?: string };

function purposeHelp(query: string, extensions: ExtensionRegistry): PurposeHelp | undefined {
  if (customEdit(query)) return { matches: [customDataMatch()] };
  switch (editPurpose(query)) {
    case "chart": {
      const match = chartMatch(extensions);
      return match ? { matches: [match] } : { matches: [], message: "This host has no extension for creating native charts." };
    }
    case "create-table":
      return { matches: [editMatch(examples.addTable)] };
    case "align-cells":
      return {
        matches: [
          editMatch({
            type: "setParagraphStyle",
            target: { elementId: "table", cellRange: { row: 1, column: 0, rowSpan: 2, columnSpan: 1 } },
            props: { align: cellAlignment(query) },
          }),
        ],
      };
    case "insert-column":
      return { matches: [editMatch(examples.insertTableColumn), columnMatch()] };
    case "insert-row":
      return { matches: [editMatch(examples.insertTableRow)] };
    case "duplicate-slide":
      return { matches: [editMatch({ ...examples.duplicateSlide, title: { elementId: "title", text: "Suggested changes" } })] };
    case "replace-text":
      return {
        matches: [editMatch({ ...examples.replaceAllText, elementId: "table", query: "12", replacement: "15" })],
      };
    case "compose-slide": {
      const { id: _, ...example } = examples.composeSlide;
      return { matches: [editMatch({ ...example, slideId: "slide-1" })] };
    }
    case "annotate-image":
      return { matches: [annotationMatch()] };
  }
}

function combinePurposes(parts: PurposeHelp[]): PurposeHelp {
  const unique = new Map<string, EditMatch>();
  // 一つの用途の代替手順で件数を使い切る前に、各用途の最初の候補を返す。
  for (const match of [...parts.flatMap(({ matches }) => matches.slice(0, 1)), ...parts.flatMap(({ matches }) => matches.slice(1))]) {
    const key = JSON.stringify([match.type, match.extension]);
    if (!unique.has(key)) unique.set(key, match);
  }
  const message = parts.find((part) => part.message)?.message;
  return { matches: [...unique.values()].slice(0, 5), ...(message ? { message } : {}) };
}

export function searchEditHelp(query: string, extensions: ExtensionRegistry, sentence = true) {
  const text = normalize(query);
  const exact = entries.find((entry) => normalize(entry.type) === text);
  if (exact) return { matches: [editMatch(examples[exact.type as keyof typeof examples])] };
  if (sentence) {
    if (sideBySideLayout(query)) {
      const compose = editMatch(examples.composeSlide);
      const chart = /(?:グラフ|チャート|\bcharts?\b)/iu.test(query) ? chartMatch(extensions) : undefined;
      return { matches: chart ? [compose, chart] : [compose] };
    }
    const topics = queryTopics(query);
    if (topics.length > 1) {
      const byTopic = topics.map((topic) => ({ topic, help: purposeHelp(topic, extensions) }));
      const recognized = byTopic.flatMap(({ help }) => (help ? [help] : []));
      if (recognized.length) {
        const additional = byTopic.flatMap(({ topic, help }) =>
          help || !hasEditAction(topic) ? [] : [{ matches: ranked(topic).slice(0, 1) }],
        );
        return combinePurposes([...recognized, ...additional]);
      }
    }
  }
  const purpose = purposeHelp(query, extensions);
  if (purpose) return purpose;
  const matches = listed
    .filter((entry) => normalize(entry.type).includes(text) || normalize(searchDescription(entry)).includes(text))
    .slice(0, 5)
    .map((entry) => editMatch(examples[entry.type as keyof typeof examples]));
  const found = matches.length || !sentence ? matches : ranked(query);
  return found.length ? { matches: found } : { matches: found, message: "No matching operation. Omit query to list the catalog." };
}

const helpLookup = (args: { type?: string; extension?: string; query?: string }) => ({ tool: "get_edit_schema", arguments: args });

export function editLookup(type: unknown, extensions: ExtensionRegistry) {
  if (typeof type !== "string" || !type.trim()) return { lookup: helpLookup({}) };
  if (entries.some((entry) => entry.type === type)) return { lookup: helpLookup({ type }) };
  if (type.length > 200) return { lookup: helpLookup({}) };
  if (normalize(type) === "addchart") {
    const chart = chartMatch(extensions);
    return chart
      ? { lookup: helpLookup({ extension: nativeChartExample.content.extension }), alternatives: [chart] }
      : { lookup: helpLookup({}) };
  }
  const { matches } = searchEditHelp(type, extensions, false);
  return matches.length ? { lookup: helpLookup({ query: type }), alternatives: matches } : { lookup: helpLookup({}) };
}

const note =
  "Pass example as one item in propose_edits.edits. Set baseVersion to the read_deck version and label to a short description for the reviewer. Match IDs and assetId to the deck. Use includePt:true to read point values and container paths.";
type EditHelpInput = { type?: string | undefined; extension?: string | undefined; command?: string | undefined };

function creatableEntries(extensions: ExtensionRegistry) {
  return extensions.creatable().map(({ extension, description }) => ({
    extension,
    description,
    arguments: { extension },
  }));
}

export function editHelp({ type, extension, command }: EditHelpInput, extensions: ExtensionRegistry, model: ModelValidation): unknown {
  if (command !== undefined) {
    const definition = extensions.commands().find(({ name }) => name === command);
    return (
      definition && {
        command,
        tool: "propose_extension",
        description: definition.description,
        schema: compactSchema(definition.inputSchema, { hoist: true }),
        note: "Use the schema to supply arguments to propose_extension.",
      }
    );
  }
  if (extension !== undefined) {
    const creation = extensions.definition(extension)?.create;
    if (!creation) return undefined;
    return {
      type: "addContent",
      extension,
      description: creation.description,
      schema: compactSchema(jsonSchemaOf(addCustomContentSchema(extension, creation)), { hoist: true }),
      ...(extension === nativeChartExample.content.extension && nativeChartCreation(extensions) ? { example: nativeChartExample } : {}),
      note: "Pass this as an item in propose_edits.edits. Use the slideId from read_deck and an unused content.id. Position and size use points.",
    };
  }
  if (type === undefined)
    return {
      units: {
        command:
          "Commands use points for coordinates, dimensions, fontSize, insets, and line width, except the model definitions in upsertSlideMaster and upsertMasterLayout. Image regions use original pixels.",
        operation:
          "Low-level operations and the model definitions in upsertSlideMaster and upsertMasterLayout use EMU for lengths and hundredths of a point for font size.",
      },
      edits: listed.map((entry) => ({ type: entry.type, kind: entry.kind, description: description(entry) })),
      creatable: creatableEntries(extensions),
      commands: extensions.commands().map(({ name, description }) => ({ command: name, description, arguments: { command: name } })),
    };
  const entry = entries.find((e) => e.type === type);
  if (!entry) return undefined;
  return {
    type,
    schema: compactSchema(
      entry.kind === "operation"
        ? jsonSchemaOf(model.schemas[`op:${type}`] ?? entry.schema)
        : (model.commandSchema?.(entry.schema) ?? jsonSchemaOf(entry.schema)),
      { hoist: true },
    ),
    example: examples[type as keyof typeof examples],
    ...(type === "addContent" ? { creatable: creatableEntries(extensions) } : {}),
    note: `${note}${
      entry.kind === "operation" || type === "upsertSlideMaster" || type === "upsertMasterLayout"
        ? "Lengths use EMU and font sizes use hundredths of a point."
        : "Coordinates, dimensions, and font sizes use points."
    }`,
  };
}
