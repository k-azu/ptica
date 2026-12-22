import { applyTablePreset } from "@ptica/core/engine";
import { chartExtension } from "@ptica/extension-chart";
import { Editor, ExtensionRegistry, locateElement } from "@ptica/extension-office/app-api";
import { createEmptyDeck, createFrame, createImage, createSlide, createTable, tableCellAt } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { annotationExample, nativeChartExample } from "./edit-examples.ts";
import { createDeckTools } from "./index.ts";

function setup(withChart = true) {
  const deck = createEmptyDeck();
  deck.assets.push({ id: "screen", kind: "image", uri: "asset:screen", mimeType: "image/png", pixelWidth: 1000, pixelHeight: 600 });
  deck.slides.push(
    createSlide("slide-1", [
      createTable("table", createFrame(0, 0, 160 * 12700, 1000000), 3, 1),
      createImage("screenshot", "screen", createFrame(0, 1000000, 3000000, 1800000)),
    ]),
  );
  const editor = new Editor(deck, { extensions: withChart ? chartExtension.model : new ExtensionRegistry() });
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

it.each([
  ["PowerPointで編集できる棒グラフを追加", "addContent", "content.input.series"],
  ["棒グラフを置いて", "addContent", "content.input.series"],
  ["集計結果をスライドに棒グラフで載せたい", "addContent", "content.input.series"],
  ["グラフをもう一つ足したい", "addContent", "content.input.series"],
  ["表の右端に前年比の列を足す", "insertTableColumn", "elementId"],
  ["表の右端に項目を増やす", "insertTableColumn", "elementId"],
  ["一覧表の右側に担当欄を設けたい", "insertTableColumn", "elementId"],
  ["表の一番左に分類の欄を追加して", "insertTableColumn", "elementId"],
  ["テーブルの途中に列を入れて", "insertTableColumn", "elementId"],
  ["画像の保存ボタンを赤枠で囲んで注釈", "annotateImage", "region"],
  ["検索ボタンを囲って説明を添える", "annotateImage", "region"],
  ["画面キャプチャの一部をハイライトして補足を書く", "annotateImage", "region"],
  ["入力欄に枠を付けて使い方のラベルを添える", "annotateImage", "region"],
] as const)('applies the smallest example found for "%s" as it is', (query, type, required) => {
  const { call, editDeck } = setup();
  const found = call("get_edit_schema", { query });
  expect(found.isError).toBe(false);
  const [match] = found.value.matches;
  expect(match).toMatchObject({ type, required: expect.arrayContaining([required]), example: { type } });
  if (type === "addContent")
    expect(match).toMatchObject({
      extension: "ptica.chart",
      required: expect.arrayContaining(["content.input.series[].color"]),
      example: { content: { extension: "ptica.chart" } },
    });
  expect(editDeck(match.example)).toMatchObject({ isError: false, value: { changeId: expect.any(String) } });
});

it("runs the example that adds a column, sets widths and fills values in one edit, and keeps the table's width and format", () => {
  const { call, editor, editDeck } = setup();
  const before = locateElement(editor.deck, "table")!.element;
  if (before.type !== "table") throw new Error("Table not found.");
  const [, { workflow }] = call("get_edit_schema", { query: "表に列を追加" }).value.matches;
  expect(workflow.edits.map((edit: { type: string }) => edit.type)).toEqual(["resizeTableAxis", "changeTableAxis", "pasteTableTsv"]);
  const result = editDeck(...workflow.edits);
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

it("操作名でも検索でき、見つからない用途には空の候補を返す", () => {
  const { call } = setup();
  expect(call("get_edit_schema", { query: "setPlainText" }).value.matches[0].type).toBe("setPlainText");
  expect(call("get_edit_schema", { query: "天気予報" })).toMatchObject({ isError: false, value: { matches: [] } });
  for (const query of [
    "棒グラフを置き換えて",
    "棒グラフを再配置",
    "棒グラフを差し替えて",
    "フローチャートを作って",
    "replace the bar chart",
  ])
    expect(call("get_edit_schema", { query }).value.matches).not.toContainEqual(expect.objectContaining({ type: "addContent" }));
  for (const query of ["表の行を増やす", "図形を整列してから追加", "表紙の右端に担当欄を追加"])
    expect(call("get_edit_schema", { query }).value.matches.map(({ type }: { type: string }) => type)).not.toContain("insertTableColumn");
  expect(call("get_edit_schema", { query: "検索ボタンを置いて" }).value.matches).not.toContainEqual(
    expect.objectContaining({ type: "annotateImage" }),
  );
  expect(call("get_edit_schema", { query: " 　" }).isError).toBe(true);
  expect(call("get_edit_schema", { query: "グラフ", type: "addContent" }).isError).toBe(true);
});

it.each([
  ["表の途中に行を追加し、各欄に入力する", "insertTableRow"],
  ["セルにある18%を20%に置換し、書式は残す", "replaceAllText"],
  ["テーブル内の数字だけ訂正する", "replaceAllText"],
  ["このページをコピーして見出しを変更する", "duplicateSlide"],
  ["既存の白紙に同じ大きさの指標カードを作る", "composeSlide"],
  ["数値を変更できる棒グラフを作りたい", "addContent"],
] as const)("操作を知らない依頼「%s」に目的に合う型付きコマンドを案内する", (query, type) => {
  const { call } = setup();
  expect(call("get_edit_schema", { query }).value.matches[0]).toMatchObject({ type });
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
  expect(bare.call("get_edit_schema", { query: "標準グラフ" }).value.matches).toEqual([]);
  expect(bare.call("get_edit_schema", { type: "addChart" }).value).not.toHaveProperty("alternatives");
  expect(bare.editDeck({ type: "addChart" }).value).not.toHaveProperty("alternatives");
});

it.each([
  ["発表者ノート・スピーカーノートの本文を追加・編集する", "setSpeakerNotes"],
  ["PowerPointでデータを編集できる標準グラフ（棒グラフ）を追加", "addContent"],
  ["標準グラフ 棒グラフ", "addContent"],
  ["独自要素（グラフ）の内容を更新する", "setCustomData"],
  ["画像の一部を切り抜いて配置する（元画像のpx範囲を指定）", "addContent"],
  ["テキストボックスに説明文を追加する", "addTextBox"],
  ["スピーカーノートを書き換える", "setSpeakerNotes"],
  ["グラフの種類を変更", "setCustomData"],
  ["表のセルを編集 / グラフのデータ更新", "setCustomData"],
  ["画像の上に枠と説明文と線を追加し、まとめてグループ化する", "annotateImage"],
  ["要素を別のスライドへ移動する", "moveElement"],
  ["要素の重ね順（背面に送る）を変更する", "reorderElements"],
  ["図形の塗りつぶし色を変更する", "updateContent"],
  ["テキストボックスを追加する", "addTextBox"],
  ["図形同士を矢印コネクタで接続する", "addConnector"],
  ["表セルの文字を上下中央に揃える", "setTableCellProps"],
  ["テーマの配色を変更する", "setTheme"],
  ["複数のスライドで等間隔に並べて配置", "distribute"],
  ["ページ番号を付ける", "setPageNumbering"],
  ["要素を右に少し移動する", "moveBy"],
  ["スライドを複製する", "duplicateSlide"],
])("文「%s」で%sを先頭に返す", (query, type) => {
  const { call } = setup();
  const { matches } = call("get_edit_schema", { query }).value;
  expect(matches[0]?.type, JSON.stringify(matches.map((m: { type: string }) => m.type))).toBe(type);
  expect(matches.length).toBeLessThanOrEqual(5);
});

it("複数の用途を含む文では、それぞれの操作を返す", () => {
  const { call } = setup();
  const types = call("get_edit_schema", { query: "スライドに画像を追加し、要素の重ね順を変え、コネクタで接続する" }).value.matches.map(
    (m: { type: string }) => m.type,
  );
  expect(types).toEqual(expect.arrayContaining(["addContent", "reorderElements", "addConnector"]));
});

it.each([
  ["表の右端に項目を足し、その下に棒グラフも作ってください", ["insertTableColumn", "addContent"]],
  [
    "Add editable PowerPoint standard bar chart under heading in s1; insert rightmost column to stock-table with width 72pt while preserve table total width, headers and alternating row colors.",
    ["addContent", "insertTableColumn"],
  ],
  ["グラフを折れ線に。表の最後に行を追加", ["setCustomData", "insertTableRow"]],
  ["表のセルを編集 / グラフのデータ更新", ["setCustomData", "setPlainText"]],
  ["表の右端に備考の列を追加、要素を背面に送る", ["insertTableColumn", "reorderElements"]],
])("用途を分けて「%s」の各操作を優先し、書式の語だけでは行追加を出さない", (query, wanted) => {
  const { call } = setup();
  const { matches } = call("get_edit_schema", { query }).value;
  const types = matches.map(({ type }: { type: string }) => type);
  expect(types.slice(0, 2)).toEqual(wanted);
  expect(types.includes("insertTableRow")).toBe(wanted.includes("insertTableRow"));
});

it.each(["棒グラフを折れ線にして", "既存の棒グラフを折れ線に", "円グラフを横棒に", "convert the radar chart to a scatter plot"])(
  "変換先の種類から「%s」で既存グラフの編集を案内する",
  (query) => {
    const { call } = setup();
    const { matches } = call("get_edit_schema", { query }).value;
    expect(matches.map(({ type }: { type: string }) => type)).toEqual(["setCustomData"]);
  },
);

it("どの操作にも合う語だけの文や関係のない文には候補を返さない", () => {
  const { call } = setup();
  expect(call("get_edit_schema", { query: "今日の天気予報を教えて" }).value.matches).toEqual([]);
  expect(call("get_edit_schema", { query: "これを追加して" }).value.matches).toEqual([]);
});

it("グラフの作成と編集を区別し、編集では要素を残す", () => {
  const { call, editDeck } = setup();
  const first = (query: string) => call("get_edit_schema", { query }).value.matches[0].type;
  expect(first("棒グラフを追加してデータを入れる")).toBe("addContent");
  expect(first("グラフを折れ線に変える")).toBe("setCustomData");
  expect(call("get_edit_schema", { query: "グラフの値を更新" }).value.matches.map((m: { type: string }) => m.type)).not.toContain(
    "addContent",
  );
  const { matches } = call("get_edit_schema", { query: "標準グラフ" }).value;
  expect(editDeck(matches[0].example).isError).toBe(false);
});

it("グラフの引数の誤りに、直す位置と使える形を返す", () => {
  const { editDeck } = setup();
  const { isError, value } = editDeck({
    type: "addContent",
    slideId: "slide-1",
    content: {
      type: "custom",
      extension: "ptica.chart",
      id: "chart",
      x: 0,
      y: 0,
      width: 300,
      height: 200,
      input: { kind: "bar", title: "", categories: ["東"], series: [{ name: "数", values: [1], color: "accent1" }] },
    },
  });
  expect(isError).toBe(true);
  expect(value.error).toContain("input.series.0.color");
  expect(value.error).toContain('"theme"');
  expect(value.error.length).toBeLessThan(3000);
});
