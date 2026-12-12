// LLMが独自要素を含むスライドを、1回の提案と1回の承認で作れることを確かめる。

import { Editor, ExtensionRegistry, locateElement } from "@ptica/extension-office/app-api";
import { addStandardMaster, type CustomElement, createEmptyDeck, createSlide } from "@ptica/extension-office/model";
import Type from "typebox";
import { describe, expect, it } from "vitest";
import { createDeckTools } from "./index.ts";

const registry = () =>
  new ExtensionRegistry({
    elements: [
      {
        id: "test:chart",
        version: 1,
        schema: Type.Object({ values: Type.Array(Type.Number()) }, { additionalProperties: false }),
        validate: (data) => ((data as { values: number[] }).values.length ? [] : ["値を1つ以上指定してください"]),
        create: {
          description: "棒グラフ。inputは{ values }",
          schema: Type.Object({ values: Type.Array(Type.Number()) }, { additionalProperties: false }),
          aspectRatio: 2,
          build: (input) => ({ data: input, name: "グラフ" }),
        },
      },
      // 縦横比を決めていない拡張は、配置で高さの指定が要る。
      {
        id: "test:note",
        version: 1,
        schema: Type.Object({}),
        create: { description: "付箋", schema: Type.Object({}), build: () => ({ data: {} }) },
      },
    ],
  });

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", []));
  const editor = new Editor(deck, { extensions: registry() });
  const tools = createDeckTools(editor, { measureText: () => ({ width: 100000, height: 254000 }) });
  const propose = (edits: unknown[]) => {
    const result = tools.execute("propose_edits", { baseVersion: editor.version, label: "テスト", edits });
    return { result, body: JSON.parse(result.content) as { proposalId?: string; error?: string } };
  };
  return { editor, tools, propose };
}

const pt = (n: number) => n * 12700;

describe("独自要素を含む配置", () => {
  it.each(["composeSlide", "addContent"] as const)("%sは明示したnullを保持し、省略時だけ空オブジェクトを渡す", (type) => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s"));
    const schema = Type.Union([Type.Null(), Type.Object({}, { additionalProperties: false })]);
    const editor = new Editor(deck, {
      extensions: new ExtensionRegistry({
        elements: [{ id: "test:input", version: 1, schema, create: { description: "入力を保持", schema, build: (data) => ({ data }) } }],
      }),
    });
    const tools = createDeckTools(editor);
    for (const supplied of [true, false]) {
      const id = supplied ? "null-input" : "omitted-input";
      const content = { type: "custom", id, extension: "test:input", width: 100, height: 50, ...(supplied ? { input: null } : {}) };
      const edit = type === "composeSlide" ? { type, id: `${id}-slide`, layout: content } : { type, slideId: "s", content };
      const before = editor.deck;
      const proposal = tools.execute("propose_edits", { baseVersion: editor.version, label: "入力の保持", edits: [edit] });
      expect(proposal.isError, proposal.content).toBe(false);
      expect(tools.accept(JSON.parse(proposal.content).proposalId)).toEqual({ ok: true });
      expect((locateElement(editor.deck, id)!.element as CustomElement).data).toEqual(supplied ? null : {});
      const after = editor.deck;
      expect(editor.undo()?.ok).toBe(true);
      expect(editor.deck).toEqual(before);
      expect(editor.redo()?.ok).toBe(true);
      expect(editor.deck).toEqual(after);
    }
  });

  it("作成できる独自要素と引数の形、既定の縦横比をget_extensionsで返す", () => {
    const { tools } = setup();
    const creatable = JSON.parse(tools.execute("get_extensions", {}).content).creatable;
    expect(creatable.map((c: { extension: string; aspectRatio?: number }) => [c.extension, c.aspectRatio])).toEqual([
      ["test:chart", 2],
      ["test:note", undefined],
    ]);
    expect(creatable[0].inputSchema.properties.values.type).toBe("array");
    const detail = (extension: string) => JSON.parse(tools.execute("get_edit_schema", { type: "addContent", extension }).content);
    expect(detail("test:chart").schema.properties.content.required).toEqual(["type", "id", "extension", "input", "width"]);
    expect(detail("test:note").schema.properties.content.required).toEqual(["type", "id", "extension", "width", "height"]);
  });

  it("composeSlideで文字と独自要素を並べたスライドを1回の提案で作り、1回のUndoで戻す", () => {
    const { editor, tools, propose } = setup();
    const { result, body } = propose([
      {
        type: "composeSlide",
        id: "chart-slide",
        layout: {
          type: "columns",
          padding: 40,
          gap: 20,
          children: [
            { type: "text", id: "caption", text: "売上の推移" },
            { type: "custom", id: "chart", extension: "test:chart", input: { values: [1, 2, 3] } },
          ],
        },
      },
    ]);
    expect(result.isError, result.content).toBe(false);
    expect(tools.accept(body.proposalId!)).toEqual({ ok: true });
    const chart = locateElement(editor.deck, "chart")!.element as CustomElement;
    expect(chart).toMatchObject({ type: "custom", extension: "test:chart", dataVersion: 1, data: { values: [1, 2, 3] }, name: "グラフ" });
    // 2列の右側。幅は配置で決まり、高さは縦横比2から求める。
    const width = (editor.deck.slideSize.cx - pt(40) * 2 - pt(20)) / 2;
    expect(chart.frame.cx).toBeCloseTo(width, -1);
    expect(chart.frame.cy).toBe(Math.round(chart.frame.cx / 2));
    expect(JSON.stringify(editor.deck.slides.at(-1)!.layout)).toContain('"elementId":"chart"');
    editor.undo();
    expect(editor.deck.slides.some((s) => s.id === "chart-slide")).toBe(false);
  });

  it("追加した独自要素の枠をupdateContentで変え、内容の編集にはsetCustomDataを案内する", () => {
    const { editor, tools, propose } = setup();
    const added = propose([
      {
        type: "addContent",
        slideId: "s",
        content: { type: "custom", id: "note", extension: "test:note", x: 10, y: 20, width: 100, height: 50 },
      },
    ]);
    expect(tools.accept(added.body.proposalId!)).toEqual({ ok: true });
    expect(locateElement(editor.deck, "note")!.element.frame).toMatchObject({ x: pt(10), y: pt(20), cx: pt(100), cy: pt(50) });
    const moved = propose([{ type: "updateContent", elementId: "note", x: 30, width: 120, rotation: 15 }]);
    expect(tools.accept(moved.body.proposalId!)).toEqual({ ok: true });
    expect(locateElement(editor.deck, "note")!.element.frame).toMatchObject({ x: pt(30), cx: pt(120), rot: 900000 });
    const text = propose([{ type: "updateContent", elementId: "note", text: "本文" }]);
    expect(text.result.isError).toBe(true);
    expect(text.result.content).toContain("setCustomData");
  });

  it("不正な引数・未登録の拡張・高さの決まらない独自要素は提案にしない", () => {
    const { tools, propose } = setup();
    const cases: [unknown, string][] = [
      [{ type: "custom", id: "a", extension: "test:chart", input: { values: "x" } }, "must be array"],
      [{ type: "custom", id: "b", extension: "test:chart", input: { values: [] } }, "値を1つ以上"],
      [{ type: "custom", id: "c", extension: "test:missing", input: {} }, "Unknown creatable extension"],
      [{ type: "custom", id: "d", extension: "test:note" }, "height"],
    ];
    for (const [content, message] of cases) {
      const { result } = propose([{ type: "composeSlide", id: `slide-${String((content as { id: string }).id)}`, layout: content }]);
      expect(result.isError, JSON.stringify(content)).toBe(true);
      expect(result.content).toContain(message);
    }
    expect(tools.pending()).toEqual([]);
  });

  it("原本への独自要素の追加を提案し、承認後にUndoで戻す", () => {
    const { editor, tools, propose } = setup();
    expect(editor.transact({ operations: addStandardMaster(editor.deck, "master") }).ok).toBe(true);
    const before = editor.deck;
    const { result, body } = propose([
      {
        type: "addDesignContent",
        designId: "master",
        content: { type: "custom", id: "x", extension: "test:note", x: 0, y: 0, width: 10, height: 10 },
      },
    ]);
    expect(result.isError, result.content).toBe(false);
    expect(editor.deck).toEqual(before);
    expect(tools.accept(body.proposalId!)).toEqual({ ok: true });
    expect(editor.deck.masters![0]!.elements.at(-1)).toMatchObject({ id: "x", type: "custom", extension: "test:note" });
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
  });
});
