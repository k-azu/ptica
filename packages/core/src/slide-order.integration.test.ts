import {
  type Changes,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  deriveTextBoxLayout,
  Editor,
  emptyChanges,
  mergeChanges,
  type Operation,
} from "@ptica/core/engine";
import { expect, it, vi } from "vitest";

const order: Changes = { scope: "order", slides: [], elements: [] };

it("merges scopes: an empty change keeps the other's, the order alone stays so only with the order, and otherwise the wider wins", () => {
  for (const other of [emptyChanges(), order]) {
    expect(mergeChanges(order, other)).toEqual(order);
    expect(mergeChanges(other, order)).toEqual(order);
  }
  const content: Changes = { scope: "slides", slides: ["a"], elements: ["text"] };
  const inserted: Changes = { scope: "deck", slides: ["new"], elements: ["new-text"] };
  const settings: Changes = { scope: "deck", slides: [], elements: [] };
  const theme: Changes = { scope: "all", slides: [], elements: [] };
  const cases: [Changes, Changes, Changes["scope"]][] = [
    [emptyChanges(), emptyChanges(), "slides"],
    [emptyChanges(), content, "slides"],
    [emptyChanges(), inserted, "deck"],
    [emptyChanges(), theme, "all"],
    [content, content, "slides"],
    [order, content, "deck"],
    [order, inserted, "deck"],
    [order, settings, "deck"],
    [order, theme, "all"],
    [content, inserted, "deck"],
    [content, theme, "all"],
    [inserted, settings, "deck"],
    [inserted, theme, "all"],
  ];
  for (const [a, b, scope] of cases) {
    expect(mergeChanges(a, b).scope).toBe(scope);
    expect(mergeChanges(b, a).scope).toBe(scope);
    expect(mergeChanges(mergeChanges(a, b), a).scope).toBe(scope);
  }
});

it("ページの追加・削除は既存本文を計測せず、新規ページのグループ内だけ自動調整する", () => {
  const measure = vi.fn(() => ({ width: 500000, height: 200000 }));
  const editor = new Editor(fixture(), { deriveOperations: (deck, changes) => deriveTextBoxLayout(deck, changes, measure) });
  const original = editor.deck.slides;
  expect(editor.transact({ operations: [{ type: "insertSlide", index: 1, slide: createSlide("blank") }] }).ok).toBe(true);
  expect(editor.transact({ operations: [{ type: "deleteSlide", slideId: "blank" }] }).ok).toBe(true);
  expect(measure).not.toHaveBeenCalled();
  const slide = createSlide("new", [
    createGroup("group", [
      createTextBox(
        "new-text",
        createFrame(0, 0, 1000000, 100000),
        createTextBody([createParagraph([createTextRun("追加した本文")])], { autofit: { kind: "resizeShape" } }),
      ),
    ]),
  ]);
  expect(editor.transact({ operations: [{ type: "insertSlide", index: 1, slide }] }).ok).toBe(true);
  expect(measure).toHaveBeenCalledTimes(1);
  expect(editor.deck.slides[0]).toBe(original[0]);
  expect(editor.deck.slides[2]).toBe(original[1]);
  const inserted = editor.deck;
  measure.mockClear();
  editor.undo();
  expect(editor.deck.slides).toEqual(original);
  editor.redo();
  expect(editor.deck).toEqual(inserted);
  expect(editor.transact({ operations: [{ type: "deleteSlide", slideId: "new" }] }).ok).toBe(true);
  expect(measure).not.toHaveBeenCalled();
  editor.undo();
  expect(editor.deck).toEqual(inserted);
});

it("measures every slide when an inserted slide comes with a change to the theme", () => {
  const measure = vi.fn(() => ({ width: 500000, height: 200000 }));
  const editor = new Editor(fixture(), { deriveOperations: (deck, changes) => deriveTextBoxLayout(deck, changes, measure) });
  const result = editor.transact({
    operations: [
      { type: "insertSlide", index: 1, slide: createSlide("blank") },
      { type: "setDeckProps", props: { theme: editor.deck.theme } },
    ],
  });
  expect(result.ok).toBe(true);
  expect(result.ok && result.changes.scope).toBe("all");
  expect(measure).toHaveBeenCalled();
});

it("追加ページの要素IDの重複や不正なレイアウト参照は拒否する", () => {
  const editor = new Editor(fixture());
  const before = editor.deck;
  const duplicate = createSlide("duplicate", [...before.slides[0]!.elements]);
  expect(editor.transact({ operations: [{ type: "insertSlide", index: 1, slide: duplicate }] })).toMatchObject({
    ok: false,
    errors: [{ code: "duplicate-id" }],
  });
  expect(
    editor.transact({
      operations: [
        { type: "insertSlide", index: 1, slide: { ...createSlide("invalid"), layout: { type: "element", elementId: "missing" } } },
      ],
    }).ok,
  ).toBe(false);
  expect(editor.deck).toBe(before);
  expect(editor.version).toBe(0);
});

function fixture() {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("a", [
      createTextBox(
        "text",
        createFrame(0, 0, 1000000, 100000),
        createTextBody([createParagraph([createTextRun("本文")])], { autofit: { kind: "resizeShape" } }),
      ),
    ]),
    createSlide("b"),
  );
  deck.slides[0]!.layout = { type: "element", elementId: "text" };
  return deck;
}

it("並べ替えは文字を再計測せず、ホストへの通知とUndo/Redoで表示順だけを変える", () => {
  const measure = vi.fn(() => ({ width: 1000000, height: 100000 }));
  const derive = vi.fn((deck, changes) => deriveTextBoxLayout(deck, changes, measure));
  const editor = new Editor(fixture(), { deriveOperations: derive });
  const original = editor.deck.slides;
  const events: Changes[] = [];
  editor.subscribe((event) => events.push(event.changes));
  const operations: Operation[] = [{ type: "moveSlide", slideId: "a", index: 1 }];
  const proposal = editor.propose({ baseVersion: 0, operations });
  expect(proposal.changes).toEqual(order);
  expect(editor.transact({ operations }).ok).toBe(true);
  expect(editor.deck.slides).toEqual(original.toReversed());
  expect(editor.deck.slides[1]).toBe(original[0]);
  editor.undo();
  expect(editor.deck.slides).toEqual(original);
  editor.redo();
  expect(editor.deck.slides).toEqual(original.toReversed());
  expect(events).toEqual([order, order, order]);
  expect(derive).toHaveBeenCalledTimes(2);
  expect(measure).not.toHaveBeenCalled();
});

it("移動と同時の内容変更は通常どおり計測・検証し、導出操作の不正も拒否する", () => {
  const measure = vi.fn(() => ({ width: 1000000, height: 100000 }));
  const editor = new Editor(fixture(), { deriveOperations: (deck, changes) => deriveTextBoxLayout(deck, changes, measure) });
  const move: Operation = { type: "moveSlide", slideId: "a", index: 1 };
  const result = editor.transact({ operations: [move, { type: "setElementProps", elementId: "text", props: { name: "変更" } }] });
  expect(result.ok && result.changes.scope).toBe("deck");
  expect(measure).toHaveBeenCalled();
  const invalid: Operation = { type: "setSlideProps", slideId: "a", props: { layout: { type: "element", elementId: "missing" } } };
  const before = editor.deck;
  expect(editor.transact({ operations: [move, invalid] })).toMatchObject({ ok: false, errors: [{ code: "invalid-layout" }] });
  expect(editor.deck).toBe(before);
  const derived = new Editor(fixture(), { deriveOperations: () => [invalid] });
  expect(derived.transact({ operations: [move] })).toMatchObject({ ok: false, errors: [{ code: "invalid-layout" }] });
  expect(derived.version).toBe(0);
});
