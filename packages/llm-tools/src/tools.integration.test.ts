import { getTextBody, locateElement } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { Ajv2020 } from "ajv/dist/2020.js";
import { beforeAll, describe, expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, toolDefinitions } from "./index.ts";

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  const box = (id: string, x: number, text: string) =>
    createTextBox(id, createFrame(x, 0, 1000, 500), createTextBody([createParagraph([createTextRun(text)])]));
  deck.slides.push(createSlide("s1", [box("title", 0, "古いタイトル"), box("body", 2000, "本文")]));
  return deck;
}

const textOf = (deck: Deck, id: string) =>
  (locateElement(deck, id)!.element as ShapeElement)
    .text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "")).join(""))
    .join("\n");

function setup() {
  const editor = new Editor(sampleDeck());
  const tools = createDeckTools(editor);
  const call = (name: string, input: unknown) => {
    const r = tools.execute(name, input);
    return { ...r, value: r.isError ? toolError(r) : toolValue(r) };
  };
  return { editor, tools, call };
}

// 同じ契約を複数の入力で検証する。スキーマのコンパイルはファイル内で共有する。
const ajv = new Ajv2020({ strict: false });
let definitions: ReturnType<typeof toolDefinitions>;
beforeAll(() => {
  definitions = toolDefinitions();
  for (const definition of definitions) ajv.compile(definition.input_schema);
});

describe("全操作の単独スキーマとpropose_editsの例の一致", () => {
  const tools = createDeckTools(new Editor(createEmptyDeck()));
  const list = toolValue(tools.execute("get_edit_schema", {}));
  let accepts: ReturnType<typeof ajv.compile>;
  beforeAll(() => {
    const propose = definitions.find((d) => d.name === "propose_edits")!;
    accepts = ajv.compile(propose.input_schema);
    expect(list.edits.length).toBeGreaterThan(40);
  });
  it.each(list.edits as { type: string }[])("$type", ({ type }) => {
    const help = toolValue(tools.execute("get_edit_schema", { type }));
    expect(ajv.validate(help.schema, help.example), `${type}: ${ajv.errorsText()}`).toBe(true);
    expect(accepts({ baseVersion: 0, label: type, edits: [help.example] }), type).toBe(true);
  });
  it("未知の操作や入力属性を拒否する", () => {
    expect(tools.execute("get_edit_schema", { type: "nope" }).isError).toBe(true);
    expect(tools.execute("get_edit_schema", { extra: true }).isError).toBe(true);
  });
});

describe("toolDefinitions", () => {
  it("基本Editorで取得する操作仕様は基本図形に限り、OfficeのEditorでは元のプリセットを指定できる", async () => {
    const basic = await import("@ptica/core");
    for (const [editor, rich] of [
      [new basic.Editor(basic.createEmptyDeck()), false],
      [new Editor(createEmptyDeck()), true],
    ] as const) {
      const tools = createDeckTools(editor);
      const help = toolValue(tools.execute("get_edit_schema", { type: "addShape" }));
      expect(ajv.validate(help.schema, { ...help.example, geometry: "roundRect" })).toBe(true);
      expect(ajv.validate(help.schema, { ...help.example, geometry: "star5" })).toBe(rich);
      const props = toolValue(tools.execute("get_edit_schema", { type: "setElementProps" }));
      expect(JSON.stringify(props.schema).includes('"customGeometry"')).toBe(rich);
    }
  });
  it("初回に操作の詳細を送らず、型の取得・失敗診断・修正・承認まで進める", () => {
    const { call, tools, editor } = setup();
    expect(JSON.stringify(definitions[1]!.input_schema)).not.toContain('"paragraphs":');
    expect(definitions[1]!.input_schema.$defs).toEqual({});
    const propose = (edit: unknown) => call("propose_edits", { baseVersion: editor.version, label: "本文", edits: [edit] });
    const bad = propose({ type: "setPlainText", elementId: "title", text: 33 });
    expect(bad.isError).toBe(true);
    expect(bad.value.lookup).toEqual({ tool: "get_edit_schema", arguments: { type: "setPlainText" } });
    expect(call(bad.value.lookup.tool, bad.value.lookup.arguments).value.schema.properties.text.type).toBe("string");
    const result = propose({ type: "setPlainText", elementId: "title", text: "修正後" });
    expect(tools.accept(result.value.proposalId).ok).toBe(true);
    expect(textOf(editor.deck, "title")).toBe("修正後");
  });
  it("provides valid JSON Schemas that accept a typical tool input", () => {
    const [read, propose] = definitions;
    expect(ajv.validate(read!.input_schema, {})).toBe(true);
    const input = {
      baseVersion: 0,
      label: "タイトルを変更",
      edits: [
        { type: "setPlainText", elementId: "title", text: "新しいタイトル" },
        { type: "setElementProps", elementId: "title", props: { name: "Title" } },
      ],
    };
    expect(ajv.validate(propose!.input_schema, input), ajv.errorsText()).toBe(true);
    expect(ajv.validate(propose!.input_schema, { ...input, edits: [{ type: "bogus" }] })).toBe(false);
  });
});

describe("createDeckTools", () => {
  it("最初のページ一覧から対象の本文・位置だけを取得し、ほかの要素を応答に含めない", () => {
    const { call } = setup();
    const summary = call("read_deck", {}).value;
    expect(summary.slides[0]).toMatchObject({ id: "s1", elementCount: 2, title: "古いタイトル" });
    expect(summary.slides[0]).not.toHaveProperty("elements");
    const one = call("read_deck", { includeModel: true, slideId: "s1", elementId: "title", includePt: true }).value;
    expect(one.element.id).toBe("title");
    expect(one.pt.slides[0].elements).toHaveLength(1);
    expect(one).not.toHaveProperty("slide");
    expect(call("read_deck", { includeModel: true, slideId: "wrong", elementId: "title" }).isError).toBe(true);
  });

  it("reads an outline with the version and text previews", () => {
    const { call } = setup();
    const r = call("read_deck", { includeElements: true });
    expect(r.isError).toBe(false);
    expect(r.value.version).toBe(0);
    expect(r.value.slides[0].elements.map((e: { id: string; text: string }) => [e.id, e.text])).toEqual([
      ["title", "古いタイトル"],
      ["body", "本文"],
    ]);
    expect(call("read_deck", { includeModel: true, slideId: "s1" }).value.slide.id).toBe("s1");
    expect(call("read_deck", { includeModel: true, slideId: "nope" }).isError).toBe(true);
  });

  it("creates a proposal without changing the document, and applies it on accept with one undo step", () => {
    const { editor, tools, call } = setup();
    call("read_deck", {});
    const r = call("propose_edits", {
      baseVersion: 0,
      label: "タイトルを変更",
      edits: [{ type: "setPlainText", elementId: "title", text: "新しいタイトル\n副題" }],
    });
    expect(r.isError).toBe(false);
    expect(r.value.changes.elements).toEqual(["title"]);
    expect(textOf(editor.deck, "title")).toBe("古いタイトル");
    expect(tools.pending().map((p) => p.label)).toEqual(["タイトルを変更"]);

    expect(tools.accept(r.value.proposalId)).toEqual({ ok: true });
    expect(textOf(editor.deck, "title")).toBe("新しいタイトル\n副題");
    expect(tools.pending()).toEqual([]);
    editor.undo();
    expect(textOf(editor.deck, "title")).toBe("古いタイトル");
  });

  it("expands commands on top of earlier edits in the same proposal", () => {
    const { editor, tools, call } = setup();
    call("read_deck", {});
    const element = createTextBox("note", createFrame(0, 1000, 1000, 500), createTextBody([createParagraph([])]));
    const r = call("propose_edits", {
      baseVersion: 0,
      label: "注記を追加",
      edits: [
        { type: "insertElement", slideId: "s1", parentId: null, index: 2, element },
        { type: "setPlainText", elementId: "note", text: "注記" },
        { type: "moveBy", elementIds: ["note"], dxPt: 1.5, dyPt: 0 },
      ],
    });
    expect(r.isError, r.content).toBe(false);
    tools.accept(r.value.proposalId);
    expect(textOf(editor.deck, "note")).toBe("注記");
    expect(locateElement(editor.deck, "note")!.element.frame.x).toBe(19050);
  });

  it("returns errors with the position of the edit so the model can fix them", () => {
    const { call } = setup();
    call("read_deck", {});
    const bad = call("propose_edits", {
      baseVersion: 0,
      label: "x",
      edits: [
        { type: "setPlainText", elementId: "title", text: "a" },
        { type: "setElementProps", elementId: "title", props: { bogus: 1 } },
      ],
    });
    expect(bad.isError).toBe(true);
    expect(bad.value.diagnostics[0].path).toEqual(["edits", 1, "props", "bogus"]);

    const missing = call("propose_edits", { baseVersion: 0, label: "x", edits: [{ type: "setPlainText", elementId: "nope", text: "a" }] });
    expect(missing.isError).toBe(true);
    expect(missing.value.error).toContain("edits[0]");
    expect(call("unknown_tool", {}).isError).toBe(true);
  });

  it("reports a conflict when the user changed the same text after the model read it", () => {
    const { editor, tools, call } = setup();
    call("read_deck", {});
    editor.transact({ operations: [{ type: "setElementProps", elementId: "title", props: { name: "user edit" } }] });
    editor.transact({
      operations: [{ type: "replaceText", elementId: "title", from: 0, to: 2, paragraphs: [createParagraph([createTextRun("新")])] }],
    });
    const r = call("propose_edits", { baseVersion: 0, label: "x", edits: [{ type: "setPlainText", elementId: "title", text: "LLM" }] });
    expect(r.isError).toBe(true);
    expect(r.value.conflicts).toMatchObject([{ code: "concurrent-edit", target: "element:title" }]);
    expect(r.value.version).toBe(2);
    expect(tools.pending()).toEqual([]);
  });

  it("asks to read again when the base version was never read", () => {
    const { editor, call } = setup();
    editor.transact({ operations: [{ type: "setElementProps", elementId: "title", props: { name: "x" } }] });
    const r = call("propose_edits", { baseVersion: 0, label: "x", edits: [{ type: "moveBy", elementIds: ["title"], dxPt: 1, dyPt: 0 }] });
    expect(r.isError).toBe(true);
    expect(r.value.error).toContain("read_deck");
  });
});

it("LLMが表のセルを読み、指定セルだけの変更を提案・承認・Undoできる", () => {
  const { editor, tools, call } = setup();
  const table = createTable("table", createFrame(0, 0, 3000000, 1500000), 2, 2);
  expect(editor.transact({ operations: [{ type: "insertElement", slideId: "s1", parentId: null, index: 2, element: table }] }).ok).toBe(
    true,
  );
  const before = editor.deck;
  const outline = call("read_deck", { includeElements: true });
  expect(outline.value.slides[0].elements[2].table).toEqual({ rows: 2, columns: 2, cells: 4 });
  const proposal = call("propose_edits", {
    baseVersion: editor.version,
    label: "セル変更",
    edits: [{ type: "setPlainText", elementId: table.id, cellId: table.cells[1]!.id, text: "新しい本文" }],
  });
  expect(proposal.isError, proposal.content).toBe(false);
  expect(editor.deck).toBe(before);
  expect(tools.accept(proposal.value.proposalId)).toEqual({ ok: true });
  expect(getTextBody(editor.deck, table.id, table.cells[1]!.id).paragraphs[0]!.inlines[0]).toMatchObject({ text: "新しい本文" });
  expect(getTextBody(editor.deck, table.id, table.cells[0]!.id).paragraphs[0]!.inlines).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("表・画像・図形・書式を一つの提案にまとめ、承認とUndo/Redoで完全に戻せる", () => {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "photo", kind: "image", uri: "asset:photo", mimeType: "image/png", pixelWidth: 800, pixelHeight: 400 });
  const editor = new Editor(deck),
    before = editor.deck,
    tools = createDeckTools(editor);
  const outline = toolValue(tools.execute("read_deck", {}));
  expect(outline.assets).toEqual([{ id: "photo", mimeType: "image/png", pixelWidth: 800, pixelHeight: 400 }]);
  const rect = { x: 8, y: 16, width: 240, height: 157.5 };
  const edits = [
    { type: "addSlide", id: "s" },
    { type: "addTextBox", slideId: "s", id: "title", rect, text: "表題\n副題" },
    { type: "addShape", slideId: "s", id: "shape", rect, geometry: "ellipse" },
    { type: "addTable", slideId: "s", id: "table", rect, rows: 2, columns: 2 },
    { type: "pasteTableTsv", elementId: "table", row: 0, column: 0, text: "品目\t価格\n商品\t100" },
    { type: "mergeTableCells", elementId: "table", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } },
    { type: "changeTableAxis", elementId: "table", axis: "row", index: 2, action: "insert", sizePt: 39.5 },
    { type: "resizeTableAxis", elementId: "table", axis: "column", index: 0, sizePt: 157.5 },
    { type: "distributeTableAxis", elementId: "table", axis: "column" },
    {
      type: "setTableCellProps",
      elementId: "table",
      cellId: "table.r0c0",
      props: { fill: { kind: "solid", color: { kind: "rgb", value: "FF0000" } } },
    },
    {
      type: "setTextStyle",
      target: { elementId: "table", cellId: "table.r0c0" },
      style: { bold: true, fonts: { eastAsian: { kind: "name", value: "Meiryo UI" } } },
    },
    { type: "setParagraphStyle", target: { elementId: "table", cellId: "table.r0c0" }, props: { align: "center" } },
    { type: "addImage", slideId: "s", id: "picture", assetId: "photo", rect, mode: "cover" },
    { type: "fitImage", elementId: "picture", mode: "contain" },
  ];
  const input = { baseVersion: 0, label: "表と画像", edits };
  expect(ajv.validate(definitions[1]!.input_schema, input), ajv.errorsText()).toBe(true);
  const result = tools.execute("propose_edits", input);
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck).toBe(before);
  expect(editor.canUndo).toBe(false);
  const preview = tools.pending()[0]!.proposal.preview!;
  expect(textOf(preview, "title")).toBe("表題\n副題");
  const table = locateElement(preview, "table")!.element;
  if (table.type !== "table") throw new Error("Table not found.");
  expect(table.rows.map((r) => r.height)).toEqual([1000125, 1000125, 501650]);
  expect(table.columns.map((c) => c.width)).toEqual([1762125, 1762125]);
  expect(table.cells[0]).toMatchObject({
    columnSpan: 2,
    fill: { color: { value: "FF0000" } },
    text: { paragraphs: [{ align: "center" }, { align: "center" }] },
  });
  expect(table.cells[0]!.text.paragraphs[0]!.inlines[0]!.style).toMatchObject({ bold: true, fonts: { eastAsian: { value: "Meiryo UI" } } });
  expect(locateElement(preview, "picture")!.element).toMatchObject({
    frame: { cx: 3048000, cy: 1524000 },
    crop: { left: 0, right: 0, top: 0, bottom: 0 },
  });
  const id = toolValue(result).proposalId;
  expect(tools.accept(id)).toEqual({ ok: true });
  expect(editor.deck).toEqual(preview);
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(editor.canUndo).toBe(false);
  editor.redo();
  expect(editor.deck).toEqual(after);
  const split = tools.execute("propose_edits", {
    baseVersion: editor.version,
    label: "結合解除",
    edits: [{ type: "splitTableCell", elementId: "table", cellId: "table.r0c0" }],
  });
  expect(split.isError, split.content).toBe(false);
  expect(tools.accept(toolValue(split).proposalId)).toEqual({ ok: true });
  expect((locateElement(editor.deck, "table")!.element as typeof table).cells).toHaveLength(6);
});

it("不正な高水準編集は途中まで反映せず、位置付きの診断を返す", () => {
  const { editor, tools, call } = setup(),
    before = editor.deck;
  for (const edit of [
    { type: "addTable", slideId: "s1", id: "bad", rect: { x: 0, y: 0, width: 1, height: 1 }, rows: 0, columns: 2 },
    { type: "addImage", slideId: "s1", id: "bad", assetId: "missing", rect: { x: 0, y: 0, width: 1, height: 1 } },
    { type: "setTextStyle", target: { elementId: "title" }, style: { fonts: { bogus: "x" } } },
    { type: "mergeTableCells", elementId: "title", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } },
    { type: "setParagraphStyle", target: { elementId: "title", from: 3, to: 1 }, props: { align: "center" } },
    { type: "setTextStyle", target: { elementId: "title", from: 3, to: 1 }, style: { bold: true } },
    { type: "constructor" },
  ]) {
    const r = call("propose_edits", {
      baseVersion: 0,
      label: "不正",
      edits: [{ type: "setPlainText", elementId: "body", text: "変更" }, edit],
    });
    expect(r.isError, r.content).toBe(true);
    expect(r.value.index ?? r.value.diagnostics[0].path[1]).toBe(1);
    expect(editor.deck).toBe(before);
    expect(tools.pending()).toEqual([]);
  }
});

it("高水準の表・書式編集も同じ箇所の並行変更を上書きしない", () => {
  const { editor, tools, call } = setup();
  editor.transact({
    operations: [
      {
        type: "insertElement",
        slideId: "s1",
        parentId: null,
        index: 2,
        element: createTable("t", createFrame(0, 0, 3000000, 2000000), 2, 2),
      },
    ],
  });
  const baseVersion = editor.version;
  call("read_deck", {});
  const r = call("propose_edits", {
    baseVersion,
    label: "表の書式",
    edits: [{ type: "setTextStyle", target: { elementId: "t", cellId: "t.r0c0" }, style: { bold: true } }],
  });
  expect(r.isError, r.content).toBe(false);
  editor.transact({
    operations: [
      { type: "formatText", elementId: "t", cellId: "t.r0c0", from: 0, to: 0, style: { italic: true } },
      {
        type: "setParagraphProps",
        elementId: "t",
        cellId: "t.r0c0",
        index: 0,
        props: { endStyle: { ...getTextBody(editor.deck, "t", "t.r0c0").paragraphs[0]!.endStyle, italic: true } },
      },
    ],
  });
  const userEdit = editor.deck;
  // The proposal no longer applies, so the accept is refused with its state, and the status names the conflict.
  expect(tools.accept(r.value.proposalId)).toMatchObject({ ok: false, errors: [{ code: "proposal-needs-rebuild" }] });
  expect(tools.proposalStatus(r.value.proposalId)).toMatchObject({ conflicts: [{ code: "concurrent-edit", target: "element:t" }] });
  expect(editor.deck).toBe(userEdit);
  const conflict = call("propose_edits", {
    baseVersion,
    label: "結合",
    edits: [{ type: "mergeTableCells", elementId: "t", range: { row: 0, column: 0, rowSpan: 1, columnSpan: 2 } }],
  });
  expect(conflict.isError).toBe(true);
  expect(conflict.value.code).toBe("edit-conflict");
  expect(conflict.value.conflicts.map((c: { code: string; target: string }) => [c.code, c.target])).toEqual([
    ["concurrent-edit", "element:t"],
  ]);
  tools.reject(r.value.proposalId);
  expect(tools.pending()).toEqual([]);
  const unrelated = call("propose_edits", {
    baseVersion,
    label: "別の本文",
    edits: [{ type: "setTextStyle", target: { elementId: "body" }, style: { bold: true } }],
  });
  expect(unrelated.isError, unrelated.content).toBe(false);
  expect(tools.accept(unrelated.value.proposalId).ok).toBe(true);
  expect(getTextBody(editor.deck, "t", "t.r0c0")).toEqual(getTextBody(userEdit, "t", "t.r0c0"));
});

it("スライドの複製・重なり順・テーマの部分変更をコマンドで提案できる", () => {
  const { editor, tools, call } = setup();
  const r = call("propose_edits", {
    baseVersion: editor.version,
    label: "複製と配色",
    edits: [
      { type: "duplicateSlide", slideId: "s1", id: "s1-copy" },
      { type: "reorderElements", elementIds: ["body"], order: "back" },
      { type: "setTheme", colors: { accent1: "1F6FEB" }, fonts: { minor: { eastAsian: "Noto Sans JP" } } },
    ],
  });
  expect(r.isError, r.content).toBe(false);
  expect(tools.accept(r.value.proposalId)).toEqual({ ok: true });
  const deck = editor.deck;
  expect(deck.slides.map((s) => s.id)).toEqual(["s1", "s1-copy"]);
  expect(deck.slides[1]!.elements.map((e) => e.id)).not.toContain("title");
  expect(deck.slides[0]!.elements.map((e) => e.id)).toEqual(["body", "title"]);
  expect(deck.theme.colors.accent1).toBe("1F6FEB");
  expect(deck.theme.fonts.minor.eastAsian).toBe("Noto Sans JP");
  expect(deck.theme.fonts.minor.latin).toBe(createEmptyDeck().theme.fonts.minor.latin);
  const missing = call("propose_edits", {
    baseVersion: editor.version,
    label: "存在しないマスター",
    edits: [{ type: "setTheme", masterId: "none", colors: { accent1: "000000" } }],
  });
  expect(missing.content).toContain("No master with its own theme");
});

it("メタデータの提案・承認・読み取り・Undoを共通操作で扱う", () => {
  const { editor, tools, call } = setup();
  const before = editor.deck;
  const metadata = { "com.example.app": { recordId: "external", tags: ["要確認"] } };
  const input = {
    baseVersion: 0,
    label: "メタデータ",
    edits: [{ type: "setMetadata", target: { kind: "element", elementId: "title" }, metadata }],
  };
  expect(ajv.validate(definitions[1]!.input_schema, input), ajv.errorsText()).toBe(true);
  const result = call("propose_edits", input);
  expect(result.isError, result.content).toBe(false);
  expect(editor.deck).toBe(before);
  expect(tools.accept(result.value.proposalId)).toEqual({ ok: true });
  expect(call("read_deck", { includeModel: true, slideId: "s1" }).value.slide.elements[0].metadata).toEqual(metadata);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
});

it("文書とセクションのメタデータを概要から読める", () => {
  const { editor, call } = setup();
  const metadata = { app: { status: "要確認" } };
  expect(editor.transact({ operations: [{ type: "setMetadata", target: { kind: "deck" }, metadata }] }).ok).toBe(true);
  expect(call("read_deck", {}).value.metadata).toEqual(metadata);
});

describe("フォントの一覧と診断", () => {
  const useFont = (call: ReturnType<typeof setup>["call"], baseVersion: number, value: string) =>
    call("propose_edits", {
      baseVersion,
      label: "フォント",
      edits: [{ type: "setTextStyle", target: { elementId: "title" }, style: { fonts: { latin: { kind: "name", value } } } }],
    });

  it("概要に選べるフォントを用途別に返し、置き換わりうるフォントがあるときだけ fontIssues を返す", () => {
    const { call } = setup();
    // フォントの一覧は毎回の概要には付けず、求められたときだけ返す。
    expect(call("read_deck", {}).value.fontCatalog).toBeUndefined();
    const read = call("read_deck", { includeFonts: true }).value;
    expect(read.fontCatalog.latin).toContain("Arial");
    expect(read.fontCatalog.eastAsian).toContain("游ゴシック");
    expect(read.fontCatalog.latin).not.toContain("游ゴシック");
    expect(read.fontIssues).toBeUndefined();
  });

  it("提案で新たに使った置き換わりうるフォントだけを返し、元からある問題は繰り返さない", () => {
    const { editor, tools, call } = setup();
    const first = useFont(call, 0, "Company Font").value;
    expect(first.fontIssues).toEqual([expect.objectContaining({ code: "font-not-in-catalog", font: "Company Font" })]);
    expect(tools.accept(first.proposalId)).toEqual({ ok: true });
    expect(call("read_deck", {}).value.fontIssues).toEqual([expect.objectContaining({ font: "Company Font" })]);
    // 同じフォントのままの提案では知らせない。標準環境に入るフォントへの変更でも知らせない。
    expect(useFont(call, editor.version, "Company Font").value.fontIssues).toBeUndefined();
    expect(useFont(call, editor.version, "Arial").value.fontIssues).toBeUndefined();
  });

  it("ホストの一覧と想定する環境を使う", () => {
    const editor = new Editor(sampleDeck());
    const tools = createDeckTools(editor, {
      fonts: { catalog: [{ family: "メイリオ", script: "eastAsian", category: "sans", bundled: ["windows"] }], targets: ["windows"] },
    });
    const read = toolValue(tools.execute("read_deck", { includeFonts: true }));
    expect(read.fontCatalog).toEqual({ latin: [], eastAsian: ["メイリオ"] });
    // 既定のテーマのフォントも、ホストの一覧に無ければ一覧外になる。
    expect(read.fontIssues.map((issue: { font: string }) => issue.font)).toEqual(["Aptos Display", "游ゴシック", "Aptos"]);
  });
});

it("reports invalid content for the core model as an invalid edit", async () => {
  // The content of addContent is one of several schemas. The check once skipped such a list, so expanding the edit threw.
  const basic = await import("@ptica/core");
  const editor = new basic.Editor(basic.createEmptyDeck());
  const tools = createDeckTools(editor);
  for (const content of [{ type: "text", id: "t1", text: 5, x: 10, y: 10, width: 100, height: 50 }, { type: "bogus" }]) {
    const result = tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "edit",
      edits: [
        { type: "addSlide", id: "s" },
        { type: "addContent", slideId: "s", content },
      ],
    });
    expect(result.isError).toBe(true);
    expect(toolError(result).error).toMatch(/^Invalid edit/);
  }
});
