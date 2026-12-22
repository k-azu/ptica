// An LLM makes a slide with custom elements in one edit.

import { Editor, ExtensionRegistry, locateElement, type Operation } from "@ptica/extension-office/app-api";
import { addStandardMaster, type CustomElement, createEmptyDeck, createFrame, createSlide } from "@ptica/extension-office/model";
import Type from "typebox";
import { describe, expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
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
  const editDeck = (edits: unknown[]) => {
    const result = tools.execute("edit_deck", { baseVersion: editor.version, title: "テスト", edits });
    return { result, body: result.isError ? toolError(result) : toolValue<{ changeId: string }>(result) };
  };
  return { editor, tools, editDeck };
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
      const result = tools.execute("edit_deck", { baseVersion: editor.version, title: "入力の保持", edits: [edit] });
      expect(result.isError, result.content).toBe(false);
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
    const creatable = toolValue(tools.execute("get_extensions", {})).creatable;
    expect(creatable.map((c: { extension: string; aspectRatio?: number }) => [c.extension, c.aspectRatio])).toEqual([
      ["test:chart", 2],
      ["test:note", undefined],
    ]);
    expect(creatable[0].inputSchema.properties.values.type).toBe("array");
    const detail = (extension: string) => toolValue(tools.execute("get_edit_schema", { type: "addContent", extension }));
    expect(detail("test:chart").schema.properties.content.required).toEqual(["type", "id", "extension", "input", "width"]);
    expect(detail("test:note").schema.properties.content.required).toEqual(["type", "id", "extension", "width", "height"]);
  });

  it("makes a slide of text and custom elements with composeSlide in one edit, which one undo takes back", () => {
    const { editor, editDeck } = setup();
    const { result } = editDeck([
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
    const { editor, editDeck } = setup();
    editDeck([
      {
        type: "addContent",
        slideId: "s",
        content: { type: "custom", id: "note", extension: "test:note", x: 10, y: 20, width: 100, height: 50 },
      },
    ]);
    expect(locateElement(editor.deck, "note")!.element.frame).toMatchObject({ x: pt(10), y: pt(20), cx: pt(100), cy: pt(50) });
    editDeck([{ type: "updateContent", elementId: "note", x: 30, width: 120, rotation: 15 }]);
    expect(locateElement(editor.deck, "note")!.element.frame).toMatchObject({ x: pt(30), cx: pt(120), rot: 900000 });
    const text = editDeck([{ type: "updateContent", elementId: "note", text: "本文" }]);
    expect(text.result.isError).toBe(true);
    expect(text.result.content).toContain("setCustomData");
  });

  it("applies nothing for wrong arguments, an unknown extension or a custom element without a height", () => {
    const { tools, editDeck } = setup();
    const cases: [unknown, string][] = [
      [{ type: "custom", id: "a", extension: "test:chart", input: { values: "x" } }, "must be array"],
      [{ type: "custom", id: "b", extension: "test:chart", input: { values: [] } }, "値を1つ以上"],
      [{ type: "custom", id: "c", extension: "test:missing", input: {} }, "Unknown creatable extension"],
      [{ type: "custom", id: "d", extension: "test:note" }, "height"],
    ];
    for (const [content, message] of cases) {
      const { result } = editDeck([{ type: "composeSlide", id: `slide-${String((content as { id: string }).id)}`, layout: content }]);
      expect(result.isError, JSON.stringify(content)).toBe(true);
      expect(result.content).toContain(message);
    }
    expect(tools.changes.list()).toEqual([]);
  });

  it("adds a custom element to a master, and one undo removes it", () => {
    const { editor, editDeck } = setup();
    expect(editor.transact({ operations: addStandardMaster(editor.deck, "master") }).ok).toBe(true);
    const before = editor.deck;
    const { result } = editDeck([
      {
        type: "addDesignContent",
        designId: "master",
        content: { type: "custom", id: "x", extension: "test:note", x: 0, y: 0, width: 10, height: 10 },
      },
    ]);
    expect(result.isError, result.content).toBe(false);
    expect(editor.deck.masters![0]!.elements.at(-1)).toMatchObject({ id: "x", type: "custom", extension: "test:note" });
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
  });
});

describe("extensions that cannot do what the agent asked", () => {
  const cyclic: Record<string, unknown> = {};
  cyclic.self = cyclic;
  const extensions = () =>
    new ExtensionRegistry({
      elements: (
        [
          [
            "test:throws",
            () => {
              throw new TypeError("extension exploded");
            },
          ],
          ["test:nothing", () => undefined],
          ["test:cyclic", () => ({ data: cyclic })],
        ] as const
      ).map(([id, build]) => ({
        id,
        version: 1,
        schema: Type.Object({}, { additionalProperties: true }),
        create: { description: "Test", schema: Type.Object({}), aspectRatio: 1, build: build as never },
      })),
      commands: [
        {
          name: "test.addSlide",
          description: "Add a slide",
          schema: Type.Object({ id: Type.String(), noop: Type.Optional(Type.Boolean()), fail: Type.Optional(Type.Boolean()) }),
          execute: (deck, args): Operation[] => {
            const input = args as { id: string; noop?: boolean; fail?: boolean };
            if (input.fail) throw new Error("bad command argument");
            if (input.noop) return [];
            return [{ type: "insertSlide", index: deck.slides.length, slide: createSlide(input.id) }];
          },
        },
      ],
    });
  const setup = () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s"));
    const editor = new Editor(deck, { extensions: extensions() });
    return { editor, tools: createDeckTools(editor) };
  };
  const body = (result: { content: string; isError: boolean }) => toolError<{ index?: number }>(result);

  it("reports an extension that throws or returns invalid content as an error of that edit", () => {
    const { tools } = setup();
    const add = (extension: string) =>
      body(
        tools.execute("edit_deck", {
          baseVersion: 0,
          title: "Custom",
          edits: [
            { type: "addSlide", id: "other" },
            { type: "addContent", slideId: "s", content: { type: "custom", id: "c", extension, x: 0, y: 0, width: 100 } },
          ],
        }),
      );
    expect(add("test:throws")).toMatchObject({ code: "extension-create", index: 1, error: expect.stringContaining("extension exploded") });
    expect(add("test:nothing")).toMatchObject({ code: "extension-data", index: 1 });
    expect(add("test:cyclic")).toMatchObject({ code: "extension-data", index: 1 });
    expect(tools.changes.list()).toEqual([]);
  });

  it("reads the elements of a deck whose extension cannot summarize its element", () => {
    const registry = new ExtensionRegistry({
      elements: [
        {
          id: "test:summary",
          version: 1,
          schema: Type.Object({}),
          summarize: () => {
            throw new Error("summary crash");
          },
          create: { description: "Test", schema: Type.Object({}), aspectRatio: 1, build: () => ({ data: {} }) },
        },
      ],
    });
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [registry.createElement("test:summary", "c", {}, createFrame(0, 0, 1000, 1000))]));
    const read = createDeckTools(new Editor(deck, { extensions: registry })).execute("read_deck", { includeElements: true });
    expect(read.isError, read.content).toBe(false);
    expect(read.content).toContain('"id":"c"');
  });

  it("reports a command that makes no change, and the message of one that fails", () => {
    const { tools } = setup();
    const run = (args: object) =>
      tools.execute("run_extension_command", { baseVersion: 0, command: "test.addSlide", arguments: args, title: "Run" });
    expect(body(run({ id: "s2", noop: true })).code).toBe("no-changes");
    expect(body(run({ id: "s2", fail: true }))).toMatchObject({
      code: "extension-command-failed",
      error: "Cannot execute the extension command: bad command argument",
    });
    expect(tools.changes.list()).toEqual([]);
  });

  it("adds the changes of a command to the change it names, as the definition offers", () => {
    const { editor, tools } = setup();
    const added = toolValue(tools.execute("edit_deck", { baseVersion: 0, title: "Add s2", edits: [{ type: "addSlide", id: "s2" }] }));
    const run = tools.execute("run_extension_command", {
      baseVersion: added.version,
      title: "Add s2 and s3",
      changeId: added.changeId,
      command: "test.addSlide",
      arguments: { id: "s3" },
    });
    expect(toolValue(run)).toMatchObject({ changeId: added.changeId, addedSlides: [{ slideId: "s3" }] });
    expect(editor.deck.slides.map((slide) => slide.id)).toEqual(["s", "s2", "s3"]);
    expect(tools.changes.list()).toMatchObject([{ title: "Add s2 and s3", parts: [{ members: ["slide:s2"] }, { members: ["slide:s3"] }] }]);
  });

  it("points a command that is not registered, such as a removed insert command, to the commands and to addContent", () => {
    const { tools } = setup();
    const result = body(
      tools.execute("run_extension_command", { baseVersion: 0, command: "vegaLite.insert", arguments: {}, title: "Run" }),
    );
    expect(result).toMatchObject({ code: "unknown-edit", commands: ["test.addSlide"] });
    expect(result.error).toContain("addContent");
  });
});
