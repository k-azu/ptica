// 独自要素の検証を、変わった要素だけに行うことを確かめる。編集のたびに全独自要素を検証し直さない。
import Type from "typebox";
import { expect, it } from "vitest";
import {
  type CustomElement,
  createDeck,
  createFrame,
  createShape,
  createSlide,
  customElements,
  Editor,
  ExtensionRegistry,
} from "./index.ts";
import { freezeSnapshot } from "./snapshot.ts";

const card = (id: string, value: number): CustomElement => ({
  type: "custom",
  id,
  name: "独自",
  role: "none",
  description: "",
  frame: createFrame(0, 0, 1000, 1000),
  extension: "test:card",
  dataVersion: 1,
  data: { value },
  references: { assets: {}, elements: {} },
});

it("変わっていない独自要素は、編集のたびに検証し直さない", () => {
  const validated: number[] = [];
  const registry = new ExtensionRegistry({
    elements: [
      {
        id: "test:card",
        version: 1,
        schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }),
        validate: (data) => {
          const value = (data as { value: number }).value;
          validated.push(value);
          return value < 0 ? ["負の値は使えません"] : [];
        },
      },
    ],
  });
  const deck = createDeck();
  deck.slides.push(
    createSlide("a", [card("c1", 1), card("c2", 2)]),
    createSlide("b", [createShape("r", "rect", createFrame(0, 0, 10, 10))]),
  );
  const editor = new Editor(deck, { extensions: registry });
  validated.length = 0;
  for (let i = 0; i < 5; i++)
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "r", props: { name: `r${i}` } }] }).ok).toBe(true);
  expect(validated).toEqual([]);
  // 変えた要素だけを検証する。
  expect(editor.transact({ operations: [{ type: "setCustomData", elementId: "c2", dataVersion: 1, data: { value: 5 } }] }).ok).toBe(true);
  expect(validated).toEqual([5]);
  // 覚えた結果でも、不正なデータは従来どおり拒否する。
  const rejected = editor.transact({ operations: [{ type: "setCustomData", elementId: "c1", dataVersion: 1, data: { value: -1 } }] });
  expect(rejected.ok).toBe(false);
  expect(customElements(editor.deck).map((el) => el.data)).toEqual([{ value: 1 }, { value: 5 }]);
});

it("未登録の拡張の警告は、変わっていない要素についても毎回の結果に含める", () => {
  const deck = createDeck();
  deck.slides.push(createSlide("a", [card("c1", 1), createShape("r", "rect", createFrame(0, 0, 10, 10))]));
  const editor = new Editor(deck, { extensions: new ExtensionRegistry() });
  for (let i = 0; i < 2; i++) {
    const result = editor.transact({ operations: [{ type: "setElementProps", elementId: "r", props: { name: `r${i}` } }] });
    expect(result.ok && result.diagnostics.map((d) => d.code)).toEqual(["missing-extension"]);
  }
});

function countingRegistry(validated: number[]) {
  return new ExtensionRegistry({
    elements: [
      {
        id: "test:card",
        version: 1,
        schema: Type.Object({ value: Type.Number() }, { additionalProperties: false }),
        validate: (data) => {
          const value = (data as { value: number }).value;
          validated.push(value);
          return value > 1 ? [`Too large: ${value}`] : [];
        },
      },
    ],
  });
}

it("does not validate data again when its element moves", () => {
  // Moving keeps the data object. Checking a chart with a large data set took tens of milliseconds for each move.
  const validated: number[] = [];
  const deck = createDeck();
  deck.slides.push(createSlide("a", [card("c1", 1), card("c2", 0)]));
  const editor = new Editor(deck, { extensions: countingRegistry(validated) });
  validated.length = 0;
  for (let x = 1; x <= 3; x++) {
    const frame = createFrame(x, x, 1000, 1000);
    expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "c1", props: { frame } }] }).ok).toBe(true);
  }
  expect(validated).toEqual([]);
  // Another registry checks the data itself.
  countingRegistry(validated).diagnostics(editor.deck);
  expect(validated).toEqual([1, 0]);
});

it("reports a problem of shared frozen data for each element", () => {
  const validated: number[] = [];
  const registry = countingRegistry(validated);
  const shared = { value: 2 };
  const deck = createDeck();
  deck.slides.push(
    createSlide("a", [
      { ...card("c1", 0), data: shared },
      { ...card("c2", 0), data: shared },
    ]),
  );
  const frozen = freezeSnapshot(deck);
  for (let i = 0; i < 2; i++)
    expect(registry.diagnostics(frozen).map((d) => [d.code, d.path])).toEqual([
      ["extension-data", ["elements", "c1"]],
      ["extension-data", ["elements", "c2"]],
    ]);
  expect(validated).toEqual([2]);
});
