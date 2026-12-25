import { CHART_ID, chartExtension } from "@ptica/extension-chart";
import { Editor } from "@ptica/extension-office/app-api";
import { createEmptyDeck, points, type ShapeElement } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { toolDefinitions } from "./definitions.ts";
import { createDeckTools } from "./index.ts";

const background = { kind: "solid", color: { kind: "theme", value: "lt1" } };
function editDeck(tools: ReturnType<typeof createDeckTools>, editor: Editor, edits: unknown[]) {
  tools.execute("read_deck", {});
  const result = tools.execute("edit_deck", { baseVersion: editor.version, title: "原本", edits });
  return { result, error: result.isError ? toolError(result) : undefined };
}
function accept(tools: ReturnType<typeof createDeckTools>, editor: Editor, edits: unknown[]) {
  const { result } = editDeck(tools, editor, edits);
  expect(result.isError, result.content).toBe(false);
}

it("空の文書にptでマスター・レイアウトの入力枠を作り、スライドが引き継ぐ", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  accept(tools, editor, [
    { type: "upsertSlideMaster", master: { id: "brand", name: "ブランド", background, elements: [] } },
    {
      type: "addDesignContent",
      designId: "brand",
      placeholder: "title",
      content: { type: "text", id: "brand.title", text: "", x: 40, y: 30, width: 640, height: 50, style: "title", color: "1F3A5F" },
    },
    { type: "upsertMasterLayout", layout: { id: "cover", masterId: "brand", name: "表紙", background, elements: [] } },
    {
      type: "addDesignContent",
      designId: "cover",
      placeholder: "title",
      content: {
        type: "text",
        id: "cover.title",
        text: "",
        x: 60,
        y: 160,
        width: 600,
        height: 80,
        fontSize: 40,
        verticalAlign: "middle",
        insets: { top: 4, right: 8, bottom: 4, left: 8 },
      },
    },
    {
      type: "addDesignContent",
      designId: "cover",
      content: { type: "shape", id: "cover.bar", geometry: "rect", x: 0, y: 0, width: 720, height: 12, fill: "1F3A5F" },
    },
    { type: "updateDesignContent", designId: "cover", elementId: "cover.title", y: 150, bold: true, insets: { top: 0, bottom: 0 } },
    { type: "addSlide", id: "s1", masterLayoutId: "cover" },
  ]);
  const deck = editor.deck;
  const master = deck.masters![0]!;
  expect(master.elements[0]).toMatchObject({ id: "brand.title", placeholder: { kind: "title" }, role: "title" });
  const layout = deck.masterLayouts![0]!;
  const title = layout.elements.find((el) => el.id === "cover.title") as ShapeElement;
  // レイアウトの入力枠は同じ種類のマスターの入力枠に接続する。
  expect(title.placeholder).toEqual({ kind: "title", sourceId: "brand.title" });
  expect(title.frame).toMatchObject({ x: points(60), y: points(150), cx: points(600), cy: points(80) });
  expect(title.text!.paragraphs[0]!.endStyle).toMatchObject({ size: 4000, bold: true });
  expect(layout.elements.find((el) => el.id === "cover.bar")!.frame.cy).toBe(points(12));
  const slideTitle = deck.slides[0]!.elements.find((el) => el.placeholder?.kind === "title")!;
  expect(slideTitle.frame).toMatchObject({ x: points(60), y: points(150), cx: points(600), cy: points(80) });

  expect((slideTitle as ShapeElement).text).toMatchObject({
    anchor: "middle",
    insets: { top: 0, bottom: 0, left: points(8), right: points(8) },
  });
  const view = toolValue(tools.execute("read_deck", { includePt: true, includeDesigns: true }));
  expect(view.pt.designs.find((d: { id: string }) => d.id === "cover").elements[0]).toMatchObject({
    verticalAlign: "middle",
    insets: { top: 0, bottom: 0, left: 8, right: 8 },
  });

  accept(tools, editor, [{ type: "removeDesignElement", designId: "cover", elementId: "cover.bar" }]);
  expect(editor.deck.masterLayouts![0]!.elements.map((el) => el.id)).toEqual(["cover.title"]);
  editor.undo();
  expect(editor.deck.masterLayouts![0]!.elements.map((el) => el.id)).toEqual(["cover.title", "cover.bar"]);
});

it("原本の要素は寸法の省略・IDの重複・文字以外の入力枠・存在しない原本を拒否する", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  accept(tools, editor, [{ type: "upsertSlideMaster", master: { id: "m", name: "M", background, elements: [] } }]);
  const content = { type: "text", id: "t", text: "", x: 0, y: 0, width: 100, height: 20 };
  for (const edit of [
    { type: "addDesignContent", designId: "m", content: { ...content, height: undefined } },
    { type: "addDesignContent", designId: "m", content: { ...content, id: "m" } },
    {
      type: "addDesignContent",
      designId: "m",
      placeholder: "picture",
      content: { type: "shape", id: "p", geometry: "rect", x: 0, y: 0, width: 10, height: 10 },
    },
    { type: "addDesignContent", designId: "missing", content },
    { type: "updateDesignContent", designId: "m", elementId: "missing", y: 10 },
  ])
    expect(editDeck(tools, editor, [edit]).result.isError, JSON.stringify(edit)).toBe(true);
});

it("表・グラフ・図形はrect（pt）で追加し、EMUのframeと位置の省略を拒否する", () => {
  const deck = createEmptyDeck();
  deck.slides.push({ id: "s", background: { kind: "solid", color: { kind: "theme", value: "lt1" } }, elements: [], notes: "" });
  const editor = new Editor(deck, { extensions: chartExtension.model });
  const tools = createDeckTools(editor);
  const rect = { x: 48, y: 120, width: 624, height: 160 };
  accept(tools, editor, [
    { type: "addTable", slideId: "s", id: "table", rect, rows: 2, columns: 2 },
    {
      type: "addContent",
      slideId: "s",
      content: {
        type: "custom",
        extension: CHART_ID,
        id: "chart",
        ...rect,
        y: 300,
        input: {
          kind: "bar",
          title: "売上",
          categories: ["A"],
          series: [{ name: "実績", values: [1], color: { kind: "theme", value: "accent1" } }],
        },
      },
    },
  ]);
  const [table, chart] = editor.deck.slides[0]!.elements;
  expect(table!.frame).toMatchObject({ x: points(48), y: points(120), cx: points(624) });
  expect(chart!.frame).toMatchObject({ y: points(300), cy: points(160) });
  const outline = toolValue(tools.execute("read_deck", { includeElements: true }));
  expect(outline.slides[0].elements[1].custom).toMatchObject({
    extension: CHART_ID,
    dataVersion: 3,
    summary: { title: "売上", categories: 1, series: 1 },
  });
  expect(toolDefinitions(editor.extensions).map((t) => t.name)).toContain("get_extensions");
  expect(JSON.stringify(toolDefinitions()).includes('"bubbleSizes"')).toBe(false);
  const frame = { x: 0, y: 0, cx: 100, cy: 100, rot: 0, flipH: false, flipV: false };
  expect(editDeck(tools, editor, [{ type: "addShape", slideId: "s", id: "a", frame, geometry: "rect" }]).error).toMatchObject({
    diagnostics: expect.arrayContaining([expect.objectContaining({ path: ["edits", 0, "frame"] })]),
    lookup: { tool: "get_edit_schema", arguments: { type: "addShape" } },
  });
  expect(editDeck(tools, editor, [{ type: "addShape", slideId: "s", id: "a", geometry: "rect" }]).result.isError).toBe(true);
});

it("includePtとincludeDesignsで原本の要素をptで読む", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  accept(tools, editor, [
    { type: "upsertSlideMaster", master: { id: "m", name: "M", background, elements: [] } },
    {
      type: "addDesignContent",
      designId: "m",
      placeholder: "body",
      content: { type: "text", id: "m.body", text: "", x: 40, y: 120, width: 640, height: 240, fontSize: 18 },
    },
  ]);
  const view = toolValue(tools.execute("read_deck", { includePt: true, includeDesigns: true }));
  expect(view.pt.designs).toEqual([
    {
      id: "m",
      kind: "master",
      elements: [
        expect.objectContaining({ elementId: "m.body", x: 40, y: 120, width: 640, height: 240, fontSize: 18, placeholder: "body" }),
      ],
    },
  ]);
  expect(toolValue(tools.execute("read_deck", { includePt: true })).pt.designs).toBeUndefined();
});

it("sends an edit of a slide that names a layout or a master to the commands for them", () => {
  const editor = new Editor(createEmptyDeck());
  const tools = createDeckTools(editor);
  const text = { type: "text", text: "A", x: 40, y: 30, width: 640, height: 50 };
  accept(tools, editor, [
    { type: "upsertSlideMaster", master: { id: "m", name: "M", background, elements: [] } },
    { type: "addDesignContent", designId: "m", content: { ...text, id: "m.text" } },
    { type: "upsertMasterLayout", layout: { id: "l", masterId: "m", name: "L", background, elements: [] } },
    { type: "addDesignContent", designId: "l", content: { ...text, id: "l.text" } },
  ]);
  const before = editor.deck;
  for (const [edit, design] of [
    [{ type: "updateContent", elementId: "l.text", text: "B" }, "layout l"],
    [{ type: "deleteElement", elementId: "m.text" }, "master m"],
    [{ type: "addContent", slideId: "l", content: { ...text, id: "new" } }, "layout l"],
    [{ type: "setMetadata", target: { kind: "element", elementId: "m.text" }, metadata: { a: 1 } }, "master m"],
  ] as const) {
    const { error } = editDeck(tools, editor, [edit]);
    expect(error).toMatchObject({ code: "invalid-target" });
    expect(error!.error).toContain(`the ${design}.`);
    expect(error!.error).toContain("updateDesignContent");
  }
  expect(editor.deck).toBe(before);
  // Reading by ID gives elements of slides, and names those that are not on one.
  expect(toolError(tools.execute("read_deck", { elementIds: ["l.text"] }))).toMatchObject({ code: "not-found" });
  expect(toolError(tools.execute("read_deck", { elementId: "m.text" }))).toMatchObject({ code: "not-found" });
});
