import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  duplicateSlide,
  Editor,
  type FlowLayout,
  groupElements,
  insertTemplateSlide,
  mapFlowLayout,
  points,
  reflowSlide,
  setPlainText,
  type TextMeasurer,
  validateDeck,
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

const measure: TextMeasurer = (body, width) => ({ width, height: points(body.paragraphs.length * 20) });
function fixture(): Deck {
  const deck = createEmptyDeck();
  const box = (id: string) =>
    createTextBox(
      id,
      createFrame(0, 0, points(100), points(20)),
      createTextBody([createParagraph([createTextRun("本文")])], { insets: { left: 0, top: 0, right: 0, bottom: 0 } }),
    );
  const leaf = (elementId: string): FlowLayout => ({ type: "element", elementId });
  deck.slides.push({
    ...createSlide("s", [box("title"), box("left"), box("right"), box("footer")]),
    layout: {
      type: "rows",
      gap: points(24),
      padding: points(48),
      children: [
        leaf("title"),
        { type: "columns", gap: points(32), padding: 0, widths: [2, 1], children: [leaf("left"), leaf("right")] },
        leaf("footer"),
      ],
    },
  });
  const editor = new Editor(deck);
  expect(editor.transact({ operations: reflowSlide(deck, "s", measure) }).ok).toBe(true);
  return structuredClone(editor.deck);
}

it("本文の増減に後続行が追従し、制約・書式・履歴を保持する", () => {
  const before = fixture();
  const editor = new Editor(before, { deriveOperations: (deck) => reflowSlide(deck, "s", measure) });
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "left" }, "1\n2\n3\n4\n5") }).ok).toBe(true);
  const after = editor.deck;
  const [title, left, right, footer] = after.slides[0]!.elements;
  expect(left!.frame.cy).toBe(points(100));
  expect(right!.frame.cy).toBe(points(20));
  expect(left!.frame.cx).toBeGreaterThan(right!.frame.cx);
  expect(footer!.frame.y).toBe(left!.frame.y + left!.frame.cy + points(24));
  expect(footer!.frame.y - before.slides[0]!.elements[3]!.frame.y).toBe(points(80));
  expect(title).toEqual(before.slides[0]!.elements[0]);
  expect(after.slides[0]!.layout).toEqual(before.slides[0]!.layout);
  expect(reflowSlide(after, "s", measure)).toEqual([]);
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(after);
  editor.transact({ operations: setPlainText(editor.deck, { elementId: "left" }, "短縮") });
  expect(editor.deck.slides[0]!.elements[3]!.frame).toEqual(before.slides[0]!.elements[3]!.frame);
});

describe("配置制約と通常の編集の共存", () => {
  for (const action of ["move", "delete"] as const)
    it(`${action}で対象を制約から外し、Undoで完全に復元する`, () => {
      const before = fixture(),
        editor = new Editor(before, { deriveOperations: (deck) => reflowSlide(deck, "s", measure) });
      const left = before.slides[0]!.elements[1]!;
      const operations =
        action === "move"
          ? [{ type: "setElementProps" as const, elementId: "left", props: { frame: { ...left.frame, x: -points(10) } } }]
          : [{ type: "deleteElement" as const, elementId: "left" }];
      expect(editor.transact({ operations }).ok).toBe(true);
      const managed: string[] = [];
      mapFlowLayout(editor.deck.slides[0]!.layout!, (id) => {
        managed.push(id);
        return id;
      });
      expect(managed).not.toContain("left");
      if (action === "move") expect(editor.deck.slides[0]!.elements[1]!.frame.x).toBe(-points(10));
      expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
      editor.undo();
      expect(editor.deck).toEqual(before);
    });
  it("制約の解除・新規設定で省略状態までUndoできる", () => {
    const deck = fixture(),
      editor = new Editor(deck);
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: null } }] }).ok).toBe(true);
    expect(editor.deck.slides[0]).not.toHaveProperty("layout");
    editor.undo();
    expect(editor.deck).toEqual(deck);
    editor.redo();
    const detached = editor.deck;
    editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: deck.slides[0]!.layout! } }] });
    editor.undo();
    expect(editor.deck).toEqual(detached);
  });
});

it("スライド複製とテンプレート挿入は制約の参照IDも複製する", () => {
  const deck = fixture(),
    editor = new Editor(deck);
  expect(editor.transact({ operations: duplicateSlide(editor.deck, "s") }).ok).toBe(true);
  const copy = editor.deck.slides[1]!;
  const ids: string[] = [];
  mapFlowLayout(copy.layout!, (id) => {
    ids.push(id);
    return id;
  });
  expect(ids.sort()).toEqual(copy.elements.map((e) => e.id).sort());
  expect(editor.transact({ operations: insertTemplateSlide(editor.deck, deck, "s", "template").operations }).ok).toBe(true);
  expect(editor.deck.slides.at(-1)!.layout).toBeDefined();
  expect(validateDeck(editor.deck).filter((d) => d.severity === "error")).toEqual([]);
});

it("不正な参照・重複・列の比率は受け付けない", () => {
  for (const layout of [
    { type: "element", elementId: "missing" },
    {
      type: "rows",
      padding: 0,
      gap: 0,
      children: [
        { type: "element", elementId: "left" },
        { type: "element", elementId: "left" },
      ],
    },
    { type: "columns", padding: 0, gap: 0, widths: [1, 2], children: [{ type: "element", elementId: "left" }] },
  ] satisfies FlowLayout[]) {
    const deck = fixture();
    deck.slides[0]!.layout = layout;
    expect(validateDeck(deck).some((d) => d.code === "invalid-layout")).toBe(true);
  }
});

it("グリッドの行高とコンテナの最小高さに後続行が追従する", () => {
  const deck = fixture();
  deck.slides[0]!.layout = {
    type: "grid",
    columns: 2,
    padding: 0,
    gap: points(10),
    height: points(40),
    children: ["title", "left", "right", "footer"].map((elementId) => ({ type: "element", elementId })),
  };
  const editor = new Editor(deck, { deriveOperations: (d) => reflowSlide(d, "s", measure) });
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "left" }, "1\n2\n3") }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements.map((el) => el.frame.y)).toEqual([0, 0, points(70), points(70)]);
});

it("absoluteは固定座標を保持し、グループ化は対象を自動配置から外す", () => {
  const deck = fixture();
  deck.slides[0]!.layout = {
    type: "absolute",
    padding: 0,
    gap: 0,
    children: [
      { type: "element", elementId: "left", x: points(10), y: points(20), width: points(200) },
      { type: "element", elementId: "footer", x: points(10), y: points(300), width: points(200) },
    ],
  };
  const editor = new Editor(deck, { deriveOperations: (d) => reflowSlide(d, "s", measure) });
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "left" }, "1\n2\n3") }).ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[3]!.frame.y).toBe(points(300));
  const before = editor.deck;
  expect(editor.transact({ operations: groupElements(editor.deck, ["left", "footer"], "group") }).ok).toBe(true);
  expect(editor.deck.slides[0]).not.toHaveProperty("layout");
  editor.undo();
  expect(editor.deck).toEqual(before);
});

it("同じ枠を再送しても自動配置を解除しない", () => {
  const deck = fixture(),
    editor = new Editor(deck);
  expect(
    editor.transact({
      operations: [
        { type: "setElementProps", elementId: "left", props: { frame: { ...deck.slides[0]!.elements[1]!.frame }, name: "本文" } },
      ],
    }).ok,
  ).toBe(true);
  expect(editor.deck.slides[0]!.layout).toEqual(deck.slides[0]!.layout);
});

it("人が手動移動した後に古い提案の配置制約で位置を上書きしない", () => {
  const deck = fixture(),
    editor = new Editor(deck);
  const layout = deck.slides[0]!.layout!;
  if (layout.type === "element") throw new Error("コンテナが必要です");
  const input = {
    baseVersion: 0,
    operations: [{ type: "setSlideProps" as const, slideId: "s", props: { layout: { ...layout, gap: points(30) } } }],
  };
  const frame = deck.slides[0]!.elements[1]!.frame;
  editor.transact({ operations: [{ type: "setElementProps", elementId: "left", props: { frame: { ...frame, x: frame.x + 1000 } } }] });
  expect(editor.propose(input).conflicts).toHaveLength(1);
});
