import { getTextBody, locateElement } from "@ptica/extension-office/app-api";
import { createEmptyDeck, Editor, inspectSlide, points } from "@ptica/extension-office/model";
import { describe, expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools, toolDefinitions, withEditSuggestions } from "./index.ts";

function setup() {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const propose = (edits: unknown[]) => {
    const result = tools.execute("propose_edits", { baseVersion: editor.version, label: "単位", edits });
    return { isError: result.isError, value: result.isError ? toolError(result) : toolValue(result) };
  };
  const accept = (edits: unknown[]) => {
    const { isError, value } = propose(edits);
    expect(isError, JSON.stringify(value)).toBe(false);
    expect(tools.accept(value.proposalId)).toEqual({ ok: true });
  };
  accept([
    { type: "addSlide", id: "s" },
    { type: "addTextBox", slideId: "s", id: "box", rect: { x: 10, y: 20, width: 100, height: 30 }, text: "本文\n二行目" },
    { type: "addTable", slideId: "s", id: "table", rect: { x: 0, y: 100, width: 200, height: 80 }, rows: 2, columns: 2 },
  ]);
  const el = (id: string) => locateElement(editor.deck, id)!.element;
  return { editor, tools, propose, accept, el };
}

it("一覧の位置と寸法・スライド寸法をptで返し、回転は度で返す", () => {
  const { editor, tools } = setup();
  const frame = { ...locateElement(editor.deck, "box")!.element.frame, rot: 2700000 };
  editor.transact({ operations: [{ type: "setElementProps", elementId: "box", props: { frame } }] });
  const read = toolValue(tools.execute("read_deck", { includeElements: true }));
  expect(read.slideSize).toEqual({ width: 960, height: 540 });
  expect(read.slides[0].elements[0].rect).toEqual({ x: 10, y: 20, width: 100, height: 30, rotation: 45 });
  expect(read.slides[0].elements[0]).not.toHaveProperty("frame");
  expect(toolValue(tools.execute("read_deck", {})).slideSize).toEqual({ width: 960, height: 540 });
});

it("読み取った位置・寸法・回転をそのまま使い、内部単位の端数を保って更新・作成できる", () => {
  const { editor, tools, accept, el } = setup();
  const frame = { ...el("box").frame, x: 123457, y: 7, cx: 1234567, cy: 999999, rot: 2700001 };
  editor.transact({ operations: [{ type: "setElementProps", elementId: "box", props: { frame } }] });
  const { rect } = toolValue(tools.execute("read_deck", { includeElements: true })).slides[0].elements[0];
  const detail = toolValue(tools.execute("read_deck", { elementId: "box" })).pt.slides[0].elements[0];
  const slide = toolValue(tools.execute("read_deck", { slideId: "s" })).pt.slides[0];
  expect(detail.rotation).toBe(rect.rotation);
  expect(slide.elements[0].rotation).toBe(rect.rotation);
  accept([
    { type: "updateContent", elementId: "box", ...rect, text: "回転を保って変更" },
    { type: "addTextBox", slideId: "s", id: "copy", rect },
  ]);
  expect(el("box").frame).toEqual(frame);
  expect(el("copy").frame).toEqual(frame);
  accept([{ type: "updateContent", elementId: "box", rotation: 0 }]);
  expect(el("box").frame.rot).toBe(0);
});

it("移動と表の行高・列幅をptで指定し、小数も扱う", () => {
  const { accept, el } = setup();
  accept([
    { type: "moveBy", elementIds: ["box"], dxPt: 10.5, dyPt: -5 },
    { type: "resizeTableAxis", elementId: "table", axis: "column", index: 0, sizePt: 72.25 },
    { type: "changeTableAxis", elementId: "table", axis: "row", index: 2, action: "insert", sizePt: 36 },
  ]);
  expect(el("box").frame).toMatchObject({ x: points(20.5), y: points(15) });
  const table = el("table");
  if (table.type !== "table") throw new Error("Table not found.");
  expect(table.columns[0]!.width).toBe(points(72.25));
  expect(table.rows[2]!.height).toBe(points(36));
});

it("文字・段落・罫線の長さをpt、割合を%で指定する", () => {
  const { accept, editor, el } = setup();
  accept([
    {
      type: "setTextStyle",
      target: { elementId: "box" },
      style: { fontSize: 18.5, characterSpacingPt: -0.5, kerningPt: 12, baselinePercent: 30, color: "accent1" },
    },
    {
      type: "setParagraphStyle",
      target: { elementId: "box" },
      props: {
        marginLeftPt: 18,
        indentPt: -18,
        lineSpacing: { percent: 120 },
        spaceBefore: { pt: 6 },
        bullet: { kind: "char", char: "•" },
        tabs: [{ positionPt: 72, align: "left" }],
        defaultTabSizePt: 36,
      },
    },
    {
      type: "setTableCellProps",
      elementId: "table",
      cellId: "table.r0c0",
      props: { borders: { bottom: { kind: "solid", color: "FF0000", widthPt: 2.25, dash: "solid" } } },
    },
  ]);
  const p = getTextBody(editor.deck, "box").paragraphs[1]!;
  expect(p.inlines[0]!.style).toMatchObject({
    size: 1850,
    characterSpacing: -50,
    kerning: 1200,
    baseline: 30000,
    color: { kind: "theme", value: "accent1" },
  });
  expect(p).toMatchObject({
    marginLeft: points(18),
    indent: -points(18),
    lineSpacing: { kind: "percent", value: 120000 },
    spaceBefore: { kind: "points", value: 600 },
    bullet: { kind: "char", char: "•", size: 100000 },
    tabs: [{ position: points(72), align: "left" }],
    defaultTabSize: points(36),
  });
  const table = el("table");
  if (table.type !== "table") throw new Error("Table not found.");
  expect(table.cells[0]!.borders.bottom).toEqual({ kind: "solid", color: { kind: "rgb", value: "FF0000" }, width: 28575, dash: "solid" });
  expect(table.cells[0]!.borders.top).toEqual(table.cells[1]!.borders.top);
  // nullは設定を外す。
  accept([{ type: "setParagraphStyle", target: { elementId: "box" }, props: { tabs: null, defaultTabSizePt: null } }]);
  expect(getTextBody(editor.deck, "box").paragraphs[0]!).not.toHaveProperty("tabs");
  expect(getTextBody(editor.deck, "box").paragraphs[0]!).not.toHaveProperty("defaultTabSize");
});

describe("以前のEMU・1/100ptの引数は別の大きさとして通さず、位置付きの診断と型の取得方法を返す", () => {
  it.each([
    [{ type: "moveBy", elementIds: ["box"], dx: 127000, dy: 0 }, "dx"],
    [{ type: "resizeTableAxis", elementId: "table", axis: "row", index: 0, size: 457200 }, "size"],
    [{ type: "changeTableAxis", elementId: "table", axis: "row", index: 0, action: "insert", size: 457200 }, "size"],
    [{ type: "setTextStyle", target: { elementId: "box" }, style: { size: 2400 } }, "size"],
    [{ type: "setParagraphStyle", target: { elementId: "box" }, props: { marginLeft: 228600 } }, "marginLeft"],
  ])("%j", (edit, field) => {
    const { editor, propose, tools } = setup();
    const before = editor.deck;
    const { isError, value } = propose([edit]);
    expect(isError).toBe(true);
    expect(value.diagnostics.some((d: { path: unknown[] }) => d.path.at(-1) === field)).toBe(true);
    expect(value.lookup).toEqual({ tool: "get_edit_schema", arguments: { type: edit.type } });
    expect(editor.deck).toBe(before);
    expect(tools.pending()).toEqual([]);
  });
});

it("初回に渡す操作の型にEMUの引数を含めない", () => {
  const propose = toolDefinitions().find((t) => t.name === "propose_edits")!;
  const inline = JSON.stringify(propose.input_schema);
  expect(inline).toContain("dxPt");
  expect(inline).not.toMatch(/EMU|"dx"|"size"|"frame"/);
});

it("検査結果の超過量をptで返し、移動の提案をそのまま適用するとスライド内に収まる", () => {
  const { editor, accept } = setup();
  accept([{ type: "updateContent", elementId: "box", x: -12.5, y: 530 }]);
  const inspected = inspectSlide(editor.deck, "s").issues;
  const [issue] = withEditSuggestions(editor.deck, "s", inspected);
  expect(issue).toMatchObject({ code: "outside-slide", overflow: { left: 12.5, top: 0, right: 0, bottom: 20 } });
  const suggestion = issue!.suggestions.find((s) => s.action === "move")!;
  expect(suggestion).not.toHaveProperty("dx");
  expect(suggestion.edit).toEqual({ type: "moveBy", elementIds: ["box"], dxPt: 12.5, dyPt: -20 });
  accept([suggestion.edit]);
  expect(inspectSlide(editor.deck, "s").issues).toEqual([]);
});

it("表セルの縦揃え・余白をptで変え、塗りにテーマ色の名前も使え、Undoで戻せる", () => {
  const { editor, tools, accept, propose, el } = setup();
  const before = editor.deck;
  const cell = () => (el("table") as Extract<ReturnType<typeof el>, { type: "table" }>).cells[0]!;
  const { left } = cell().text.insets;
  accept([
    {
      type: "setTableCellProps",
      elementId: "table",
      cellId: "table.r0c0",
      props: { fill: { kind: "solid", color: "accent1" }, verticalAlign: "middle", insets: { top: 2.5 } },
    },
  ]);
  expect(cell()).toMatchObject({
    fill: { kind: "solid", color: { kind: "theme", value: "accent1" } },
    text: { anchor: "middle", insets: { top: points(2.5), left } },
  });
  const view = toolValue(tools.execute("read_deck", { slideId: "s" })).pt.slides[0].elements;
  expect(view.find((e: { elementId: string }) => e.elementId === "table").cells[0].verticalAlign).toBe("middle");
  // 既存のColorの形も同じ意味で通る。
  accept([
    {
      type: "setTableCellProps",
      elementId: "table",
      cellId: "table.r0c0",
      props: { fill: { kind: "solid", color: { kind: "rgb", value: "EEEEEE" } } },
    },
  ]);
  expect(cell().fill).toEqual({ kind: "solid", color: { kind: "rgb", value: "EEEEEE" } });
  editor.undo();
  editor.undo();
  expect(editor.deck).toEqual(before);
  expect(propose([{ type: "setTableCellProps", elementId: "table", cellId: "table.r0c0", props: {} }]).isError).toBe(true);
});

it("発表者ノートを読み書きし、空文字で消せる", () => {
  const { editor, tools, accept, propose } = setup();
  accept([{ type: "setSpeakerNotes", slideId: "s", text: "話す内容\n二行目" }]);
  expect(toolValue(tools.execute("read_deck", { slideId: "s" })).pt.slides[0].notes).toBe("話す内容\n二行目");
  accept([{ type: "setSpeakerNotes", slideId: "s", text: "" }]);
  expect(editor.deck.slides[0]!.notes).toBe("");
  expect(propose([{ type: "setSpeakerNotes", slideId: "missing", text: "x" }]).isError).toBe(true);
});

it("文字行の重なりに返す行送りの修正を、そのまま適用すると標準の行送りに戻る", () => {
  const { editor, accept } = setup();
  accept([{ type: "setParagraphStyle", target: { elementId: "box" }, props: { lineSpacing: { pt: 2 } } }]);
  const issues = inspectSlide(editor.deck, "s", (body, width) => ({
    width,
    height: 0,
    lineOverlap: body.paragraphs.some((p) => p.lineSpacing.kind === "points"),
  })).issues;
  const [issue] = withEditSuggestions(editor.deck, "s", issues);
  expect(issue?.code).toBe("text-line-overlap");
  accept([issue!.suggestions[0]!.edit]);
  expect(getTextBody(editor.deck, "box").paragraphs.map((p) => p.lineSpacing)).toEqual([
    { kind: "percent", value: 100000 },
    { kind: "percent", value: 100000 },
  ]);
});

it("keeps an explicitly sized MCP text box fixed after measurement and supports content-sized labels", () => {
  const editor = new Editor(createEmptyDeck()),
    tools = createDeckTools(editor, { measureText: () => ({ width: points(42), height: points(18) }) });
  const rect = { x: 8, y: 15, width: 205, height: 70 };
  const add = { type: "addTextBox", slideId: "s", rect, text: "Short label" };
  const result = tools.execute("propose_edits", {
    baseVersion: 0,
    label: "Prepare text boxes",
    edits: [
      { type: "addSlide", id: "s" },
      { ...add, id: "fixed" },
    ],
  });
  expect(result.isError, result.content).toBe(false);
  const first = tools.pending()[0]!;
  const fixed = first.proposal.preview!.slides[0]!.elements[0]!;
  expect(fixed).toMatchObject({ frame: { cx: points(205), cy: points(70) }, text: { wrap: true, autofit: { kind: "none" } } });
  const more = tools.execute("propose_edits", {
    baseVersion: 0,
    proposalId: first.id,
    label: "Automatic label",
    edits: [{ ...add, id: "label", autofit: "resizeShape" }],
  });
  expect(more.isError, more.content).toBe(false);
  const label = tools.pending()[0]!.proposal.preview!.slides[0]!.elements[1]!;
  expect(label).toMatchObject({ text: { wrap: false, autofit: { kind: "resizeShape" } } });
  expect(label!.frame.cx).toBeLessThan(fixed!.frame.cx);
});
