import {
  addSlide,
  addStandardMaster,
  createDeck,
  createEmptyDeck,
  deleteMasterLayout,
  Editor,
  setDefaultMasterLayout,
  setPlainText,
  upsertMasterLayout,
  validateDeck,
} from "@ptica/core/app-api";
import { expect, it } from "vitest";

it("新規文書は標準マスター・6レイアウト・既定を持ち、通常の原本追加と同じ構造になる", () => {
  const deck = createDeck(),
    fromEmpty = new Editor(createEmptyDeck());
  expect(fromEmpty.transact({ operations: addStandardMaster(fromEmpty.deck, "standard") }).ok).toBe(true);
  expect(deck).toEqual(fromEmpty.deck);
  expect(deck.masters).toHaveLength(1);
  expect(deck.masterLayouts).toHaveLength(6);
  expect(deck.defaultMasterLayoutId).toBe(deck.masterLayouts![0]!.id);
  expect(deck.slides).toEqual([]);
  expect(validateDeck(deck)).toEqual([]);
  expect(() => addStandardMaster(deck, "standard")).toThrow(expect.objectContaining({ code: "duplicate-id" }));
});

it("全ての標準構成が原本に接続し、入力案内を本文に書き込まない", () => {
  const editor = new Editor(createDeck());
  for (const [i, layout] of editor.deck.masterLayouts!.entries()) {
    expect(editor.transact({ operations: addSlide(editor.deck, `s${i}`, i, layout.id) }).ok).toBe(true);
    const slide = editor.deck.slides[i]!;
    expect(slide.masterLayoutId).toBe(layout.id);
    expect(slide.elements).toHaveLength(layout.elements.length);
    expect(slide.elements.every((el) => layout.elements.some((source) => source.id === el.placeholder?.sourceId))).toBe(true);
    expect(slide.elements.every((el) => el.type === "shape" && el.text?.paragraphs.every((p) => !p.inlines.length))).toBe(true);
  }
  const layout = editor.deck.masterLayouts![0]!;
  editor.transact({
    operations: upsertMasterLayout(editor.deck, { ...layout, background: { kind: "solid", color: { kind: "rgb", value: "123456" } } }),
  });
  expect(editor.deck.slides[0]!.background).toMatchObject({ color: { value: "123456" } });
});

it("初期値を別文書や別の原本と共有しない", () => {
  const deck = createDeck(),
    other = createDeck();
  const background = deck.masterLayouts![0]!.background;
  if (background.kind !== "solid" || background.color.kind !== "theme") throw new Error("標準背景ではありません");
  background.color.value = "accent1";
  expect(deck.masterLayouts![1]!.background).toEqual(other.masterLayouts![1]!.background);
  expect(deck.masters![0]!.background).toEqual(other.masters![0]!.background);
  expect(other.masterLayouts![0]!.background).not.toEqual(background);
});

it("通常追加は常に文書の既定を使い、明示指定・白紙も原本一覧から選ぶ", () => {
  const e = new Editor(createDeck());
  const [body, comparison, , , , blank] = e.deck.masterLayouts!;
  e.transact({ operations: addSlide(e.deck, "first") });
  e.transact({ operations: setPlainText(e.deck, { elementId: e.deck.slides[0]!.elements[0]!.id }, "複製しない本文") });
  const first = e.deck.slides[0];
  e.transact({ operations: setDefaultMasterLayout(e.deck, comparison!.id) });
  expect(e.deck.slides[0]).toEqual(first);
  e.transact({ operations: addSlide(e.deck, "default") });
  expect(e.deck.slides[1]!.masterLayoutId).toBe(comparison!.id);
  e.transact({ operations: addSlide(e.deck, "explicit", 2, body!.id) });
  expect(e.deck.slides[2]!.masterLayoutId).toBe(body!.id);
  expect(e.deck.slides[2]!.elements[0]).toMatchObject({ text: { paragraphs: [{ inlines: [] }] } });
  e.transact({ operations: addSlide(e.deck, "blank", 3, blank!.id) });
  expect(e.deck.slides[3]!.masterLayoutId).toBe(blank!.id);
  expect(e.deck.slides[3]!.elements).toEqual([]);
  e.transact({ operations: addSlide(e.deck, "after-blank", 999) });
  expect(e.deck.slides[4]!.masterLayoutId).toBe(comparison!.id);
  e.transact({ operations: addSlide(e.deck, "head", 0) });
  expect(e.deck.slides[0]!.masterLayoutId).toBe(comparison!.id);
});

it("既定の削除を拒否し、別の既定に変更してから削除・Undo/Redoできる", () => {
  const e = new Editor(createDeck());
  const [first, second] = e.deck.masterLayouts!;
  expect(() => deleteMasterLayout(e.deck, first!.id)).toThrow(/default/);
  const before = e.deck;
  e.transact({ operations: setDefaultMasterLayout(e.deck, second!.id) });
  expect(e.transact({ operations: deleteMasterLayout(e.deck, first!.id) }).ok).toBe(true);
  expect(e.deck.defaultMasterLayoutId).toBe(second!.id);
  const after = e.deck;
  e.undo();
  e.undo();
  expect(e.deck).toEqual(before);
  e.redo();
  e.redo();
  expect(e.deck).toEqual(after);
  expect(e.transact({ operations: [{ type: "setDeckProps", props: { defaultMasterLayoutId: "missing" } }] })).toMatchObject({
    ok: false,
    errors: [{ code: "missing-layout" }],
  });
  expect(() => setDefaultMasterLayout(e.deck, "missing")).toThrow(expect.objectContaining({ code: "not-found" }));
  expect(() => addSlide(e.deck, "bad", 0, "missing")).toThrow(expect.objectContaining({ code: "not-found" }));
});
