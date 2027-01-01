import { applyTablePreset } from "@ptica/core/engine";
import { chartExtension } from "@ptica/extension-chart";
import {
  createEmptyDeck,
  createFrame,
  createImage,
  createSlide,
  createTable,
  Editor,
  ExtensionRegistry,
  locateElement,
  tableCellAt,
} from "@ptica/extension-office/app-api";
import { Ajv2020 } from "ajv/dist/2020.js";
import { Type } from "typebox";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { annotationExample, nativeChartExample } from "./edit-examples.ts";
import { createDeckTools } from "./index.ts";

// Builds the JSON Schemas of operations that reference shared definitions, which takes several hundred milliseconds the first time.
// It takes over a second in a full run, so give it room under concurrent load.
const HEAVY_TEST_TIMEOUT = 15_000;

function setup(withChart = true) {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "screen", kind: "image", uri: "asset:screen", mimeType: "image/png", pixelWidth: 1000, pixelHeight: 600 });
  deck.slides.push(
    createSlide("slide-1", [
      createTable("table", createFrame(0, 0, 160 * 12700, 1000000), 3, 1),
      createImage("screenshot", "screen", createFrame(0, 1000000, 3000000, 1800000)),
    ]),
  );
  const editor = new Editor(deck, {
    extensions: ExtensionRegistry.combine(
      ...(withChart ? [chartExtension.model] : []),
      new ExtensionRegistry({
        commands: [
          {
            name: "example.noop",
            description: "文書を変更しない検証用コマンド",
            schema: Type.Object({ label: Type.String() }),
            execute: () => [],
          },
        ],
      }),
    ),
  });
  expect(editor.transact({ operations: applyTablePreset(editor.deck, "table", "banded") }).ok).toBe(true);
  const tools = createDeckTools(editor, { measureText: () => ({ width: 1000000, height: 300000 }) });
  const call = (name: string, input: unknown) => {
    const result = tools.execute(name, input);
    return { isError: result.isError, value: result.isError ? toolError(result) : toolValue(result) };
  };
  return {
    call,
    editor,
    tools,
    editDeck: (...edits: unknown[]) => call("edit_deck", { baseVersion: editor.version, title: "例を実行", edits }),
  };
}

it("利用可能な操作の用途と、作成拡張・拡張コマンドの詳細の取得方法を一覧する", () => {
  const { call, editor } = setup();
  const before = editor.deck;
  const version = editor.version;
  const list = call("get_edit_schema", {});
  expect(list.isError).toBe(false);
  expect(list.value.edits).toEqual(
    expect.arrayContaining([
      { type: "addContent", kind: "command", description: expect.stringContaining("custom elements") },
      { type: "insertTableColumn", kind: "command", description: expect.stringContaining("band fills") },
      { type: "annotateImage", kind: "command", description: expect.stringContaining("Outline part of an image") },
      { type: "deleteSlide", kind: "operation", description: expect.stringContaining("Delete the specified slide") },
    ]),
  );
  expect(list.value.edits.every((entry: { description?: string }) => Boolean(entry.description?.trim()))).toBe(true);
  expect(list.value.creatable).toEqual([
    {
      extension: "ptica.chart",
      description: expect.stringContaining("PowerPoint"),
      arguments: { extension: "ptica.chart" },
    },
  ]);
  const [command] = list.value.commands;
  const help = call("get_edit_schema", command.arguments);
  expect(help.value).toMatchObject({
    command: "example.noop",
    tool: "run_extension_command",
    schema: { required: ["label"] },
  });
  expect(editor.deck).toBe(before);
  expect(editor.version).toBe(version);
});

it(
  "applies the examples of a native chart, a new column and an image annotation as the help gives them",
  {
    timeout: HEAVY_TEST_TIMEOUT,
  },
  () => {
    const { call, editDeck } = setup();
    const list = call("get_edit_schema", {}).value;
    const ajv = new Ajv2020({ strict: false });
    for (const args of [list.creatable[0].arguments, { type: "insertTableColumn" }, { type: "annotateImage" }]) {
      const help = call("get_edit_schema", args);
      expect(help.isError).toBe(false);
      expect(ajv.validate(help.value.schema, help.value.example), ajv.errorsText()).toBe(true);
      expect(editDeck(help.value.example)).toMatchObject({ isError: false, value: { changeId: expect.any(String) } });
    }
    const chart = call("get_edit_schema", list.creatable[0].arguments).value;
    expect(chart).toEqual(call("get_edit_schema", { type: "addContent", extension: "ptica.chart" }).value);
    expect(chart.example).toEqual(nativeChartExample);
    expect(chart.schema.properties.content.required).toEqual(expect.arrayContaining(["width", "input"]));
    const { height: _, ...content } = chart.example.content;
    expect(setup().editDeck({ ...chart.example, content }).isError).toBe(false);
    expect(call("get_edit_schema", { type: "addContent" }).value.creatable).toEqual(list.creatable);
  },
);

it("tells how to color the slices of a pie or doughnut chart, and takes the colors", () => {
  const { call, editDeck } = setup();
  const { schema, example } = call("get_edit_schema", { extension: "ptica.chart" }).value;
  expect(JSON.stringify(schema)).toContain("Colors of the slices of a pie or doughnut chart, one per category.");
  const { input } = example.content;
  const series = [{ ...input.series[0], pointColors: input.categories.map(() => ({ kind: "rgb", value: "C00000" })) }];
  const pie = (series: unknown) => editDeck({ ...example, content: { ...example.content, input: { ...input, kind: "pie", series } } });
  expect(pie(series).isError).toBe(false);
  expect(pie([{ ...series[0], pointColors: series[0]!.pointColors.slice(1) }]).value.error).toContain("must match the category count");
});

it("列追加の詳細に載った例で値を入れ、表全体の幅と書式を保つ", () => {
  const { call, editor, editDeck } = setup();
  const before = locateElement(editor.deck, "table")!.element;
  if (before.type !== "table") throw new Error("Table not found.");
  const { example } = call("get_edit_schema", { type: "insertTableColumn" }).value;
  expect(example).toMatchObject({ preserveWidth: true });
  const result = editDeck(example);
  expect(result.isError, JSON.stringify(result.value)).toBe(false);
  const after = locateElement(editor.deck, "table")!.element;
  if (after.type !== "table") throw new Error("Table not found.");
  expect(after.frame).toEqual(before.frame);
  expect(after.columns.map(({ width }) => width)).toEqual([80 * 12700, 80 * 12700]);
  for (const [row, expected] of ["Notes", "Reviewed", "Needs review"].entries()) {
    const original = tableCellAt(before, row, 0)!;
    expect(tableCellAt(after, row, 0)).toEqual(original);
    expect(tableCellAt(after, row, 1)).toMatchObject({
      fill: original.fill,
      borders: original.borders,
      text: { paragraphs: [{ inlines: [{ text: expected, style: original.text.paragraphs[0]!.endStyle }] }] },
    });
  }
});

it("操作名で詳細を取得でき、用途検索と詳細指定の併用を拒否する", () => {
  const { call, tools } = setup();
  expect(call("get_edit_schema", { type: "setPlainText" }).value.type).toBe("setPlainText");
  expect(tools.definitions.find(({ name }) => name === "get_edit_schema")!.input_schema.properties).toHaveProperty("query");
  expect(call("get_edit_schema", { query: "棒グラフを置いて" }).value.matches[0]).toMatchObject({
    type: "addContent",
    extension: "ptica.chart",
  });
  for (const args of [
    { type: "棒グラフを置いて" },
    { query: "棒グラフを置いて", extension: "ptica.chart" },
    { query: "図形", command: "example.noop" },
    { type: "insertTableColumn", extension: "ptica.chart" },
    { type: "addContent", command: "example.noop" },
    { command: "example.missing" },
  ]) {
    expect(call("get_edit_schema", args).isError).toBe(true);
  }
});

it("列追加の引数と、画像注釈・登録済みグラフの実行できる例をedit_deckの定義で案内する", () => {
  const { tools, editDeck } = setup();
  const definition = tools.definitions.find(({ name }) => name === "edit_deck")!;
  const { properties } = definition.input_schema as { properties: { edits: { items: { anyOf: unknown[] } } } };
  expect(properties.edits.items.anyOf).toContainEqual(
    expect.objectContaining({
      required: ["type", "elementId"],
      properties: expect.objectContaining({
        type: { type: "string", const: "insertTableColumn" },
        index: expect.objectContaining({ type: "integer" }),
        width: expect.objectContaining({ type: "number" }),
        preserveWidth: expect.objectContaining({ type: "boolean" }),
        values: expect.objectContaining({ type: "array" }),
      }),
    }),
  );
  for (const example of [annotationExample, nativeChartExample]) {
    expect(definition.description).toContain(JSON.stringify(example));
    expect(editDeck(example).isError).toBe(false);
  }
  const bare = setup(false);
  expect(bare.tools.definitions.find(({ name }) => name === "edit_deck")?.description).not.toContain("ptica.chart");
});

it("puts a space between the sentences of its descriptions and notes, and none at their end", () => {
  const { tools, call } = setup();
  const notes = ["addShape", "setElementProps"].map((type) => call("get_edit_schema", { type }).value.note as string);
  for (const text of [...tools.definitions.map(({ description }) => description), ...notes]) {
    expect(text).not.toMatch(/[a-z)]\.[A-Z][a-z]/u);
    expect(text).toBe(text.trim());
  }
});

it("answers the unknown addChart with an example that works, and with none on a host without charts", () => {
  const { call, editDeck } = setup();
  const wrongType = call("get_edit_schema", { type: "addChart" });
  const wrongEdit = editDeck({ type: "addChart" });
  for (const wrong of [wrongType, wrongEdit]) {
    expect(wrong).toMatchObject({
      isError: true,
      value: {
        lookup: { tool: "get_edit_schema", arguments: { extension: "ptica.chart" } },
        alternatives: [{ type: "addContent", extension: "ptica.chart" }],
      },
    });
    expect(setup().editDeck(wrong.value.alternatives[0].example).isError).toBe(false);
  }
  const bare = setup(false);
  expect(bare.call("get_edit_schema", {}).value.creatable).toEqual([]);
  expect(bare.call("get_edit_schema", { type: "addContent", extension: "ptica.chart" })).toMatchObject({
    isError: true,
    value: { lookup: { tool: "get_edit_schema", arguments: {} } },
  });
  expect(bare.call("get_edit_schema", { type: "addChart" }).value).not.toHaveProperty("alternatives");
  expect(bare.editDeck({ type: "addChart" }).value).not.toHaveProperty("alternatives");
});

it("distinguishes table creation, cell formatting, and changes to the table structure", () => {
  const { call, editDeck } = setup();
  const first = (query: string) => call("get_edit_schema", { query }).value.matches[0];
  for (const query of [
    "件数列を右揃えにした明細表を新規作成したい",
    "数量を右寄せにした表を追加",
    "Add a table showing product codes and right-aligned quantities",
    "Build an editable table with counts aligned to the right",
  ]) {
    expect(first(query).type, query).toBe("addTable");
  }
  for (const [query, align] of [
    ["既存の表で件数列を右揃えにして", "right"],
    ["表の金額セルを左寄せしたい", "left"],
    ["表の左の列を右寄せにする", "right"],
    ["Right-align the counts in an existing table, keeping the headings as they are", "right"],
    ["Align the values in this column to the left", "left"],
  ]) {
    const match = first(query!);
    expect(match, query).toMatchObject({ type: "setParagraphStyle", example: { target: { cellRange: { rowSpan: 2 } }, props: { align } } });
    expect(editDeck(match.example).isError).toBe(false);
  }
  for (const [query, type] of [
    ["表に列を追加して右揃えにする", "insertTableColumn"],
    ["Insert a row into this table", "insertTableRow"],
    ["Add a chart on the right", "addContent"],
  ]) {
    expect(first(query!).type, query).toBe(type);
  }
});

it("finds split slide layouts across clauses without changing table-column lookup", () => {
  const { call } = setup();
  const help = (query: string) => call("get_edit_schema", { query }).value.matches;
  for (const query of [
    "2カラムで左に箇条書き、右にグラフ",
    "画像と本文を横並び",
    "two columns with text beside a chart",
    "a side-by-side slide layout",
  ]) {
    expect(help(query)[0].type, query).toBe("composeSlide");
  }
  expect(help("表に列を追加")[0].type).toBe("insertTableColumn");
  for (const type of ["composeSlide", "addContent"]) {
    const brief = help(type);
    expect(brief[0]).toMatchObject({ type, example: { type } });
    expect(brief[0].required).toContain("type");
    const full = call("get_edit_schema", { type }).value;
    expect(full.schema).toBeDefined();
    expect(JSON.stringify(brief).length).toBeLessThan(JSON.stringify(full.schema).length);
  }
});
