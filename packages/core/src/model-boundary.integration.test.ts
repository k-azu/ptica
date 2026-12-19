import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createShape,
  createSlide,
  deckJsonSchema,
  duplicateElements,
  Editor,
  ExtensionRegistry,
  type GroupElement,
  validateDeck,
  validateOperations,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

it("グラフは登録した拡張が所有し、Coreの保存形式と操作に専用欄を持たない", () => {
  const frame = createFrame(0, 0, 1000, 1000);
  const base = { id: "c", name: "", description: "", role: "none" as const, frame };
  const chart = {
    kind: "bar",
    title: "",
    categories: ["A"],
    series: [{ name: "S", values: [1], color: { kind: "theme", value: "accent1" } }],
  };
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s"));
  const editor = new Editor(deck);
  expect(validateDeck({ ...deck, slides: [{ ...deck.slides[0], elements: [{ ...base, type: "chart", chart }] }] })).toContainEqual(
    expect.objectContaining({ code: "schema", path: ["slides", 0, "elements", 0, "type"] }),
  );
  expect(validateOperations([{ type: "setElementProps", elementId: "c", props: { chart } }])).toEqual([
    expect.objectContaining({ code: "invalid-operation", path: ["operations", 0, "props", "chart"] }),
  ]);
  expect(JSON.stringify(deckJsonSchema()).includes('"bubbleSizes"')).toBe(false);
  expect(
    editor.transact({
      operations: [
        {
          type: "insertElement",
          slideId: "s",
          parentId: null,
          index: 0,
          element: {
            ...base,
            type: "custom",
            extension: "test.chart",
            dataVersion: 1,
            data: chart,
            references: { elements: {}, assets: {} },
          },
        },
      ],
    }).ok,
  ).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(deck);
});

it("図解の配置定義は基本編集の保存スキーマに含めない", () => {
  expect(JSON.stringify(deckJsonSchema()).includes('"rootModelId"')).toBe(false);
});

it("登録なしで図解を複製して子への参照を付け替え、拡張データの更新は登録したEditorで検証する", () => {
  const group = createGroup("g", [createShape("child", "rect", createFrame(0, 0, 100, 100))]);
  const binding = { extension: "example.diagram", dataVersion: 1, data: { count: 1 }, elements: { first: "child" } };
  group.binding = binding;
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [group]));
  const bare = new Editor(deck);
  expect(bare.transact({ operations: duplicateElements(deck, ["g"]) }).ok).toBe(true);
  const copy = bare.deck.slides[0]!.elements[1] as GroupElement;
  expect(copy.binding?.elements.first).toBe(copy.children[0]!.id);
  expect(bare.undo()?.ok).toBe(true);
  expect(bare.deck).toEqual(deck);
  const change = (count: number) => ({
    type: "setElementProps" as const,
    elementId: "g",
    props: { binding: { ...binding, data: { count } } },
  });
  expect(bare.transact({ operations: [change(2)] })).toMatchObject({ ok: false, errors: [{ code: "extension-readonly" }] });
  const extensions = new ExtensionRegistry({
    groups: [
      {
        id: binding.extension,
        version: 1,
        validate(g) {
          return (g.binding!.data as { count: number }).count > 0 ? [] : ["個数は正数にしてください"];
        },
      },
    ],
  });
  const editor = new Editor(deck, { extensions });
  expect(editor.transact({ operations: [change(2)] }).ok).toBe(true);
  expect(editor.transact({ operations: [change(0)] })).toMatchObject({ ok: false, errors: [{ code: "extension-data" }] });
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(deck);
});
