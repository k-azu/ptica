import { describe, expect, it } from "vitest";
import {
  createEmptyDeck,
  createFrame,
  createImage,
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
  type Operation,
  points,
  reflowSlide,
  setPlainText,
  type TextMeasurer,
  validateDeck,
} from "./index.ts";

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
  expect(editor.transact({ operations: setPlainText(editor.deck, "left", "1\n2\n3\n4\n5") }).ok).toBe(true);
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
  editor.transact({ operations: setPlainText(editor.deck, "left", "短縮") });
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
  expect(editor.transact({ operations: setPlainText(editor.deck, "left", "1\n2\n3") }).ok).toBe(true);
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
  expect(editor.transact({ operations: setPlainText(editor.deck, "left", "1\n2\n3") }).ok).toBe(true);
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

describe("stale edits that detach an image from a new layout", () => {
  const frame = createFrame(0, 0, points(120), points(80));
  const crop = { left: 10000, right: 0, top: 0, bottom: 0 };
  const layout: FlowLayout = { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "photo" }] };

  function setup() {
    const deck = createEmptyDeck();
    deck.assets.push({ id: "asset", kind: "image", uri: "asset:asset", mimeType: "image/png", pixelWidth: 120, pixelHeight: 80 });
    deck.slides.push(createSlide("s", [createImage("photo", "asset", frame), createImage("other", "asset", frame)]), createSlide("next"));
    return new Editor(deck);
  }

  const arrange: Operation = { type: "setSlideProps", slideId: "s", props: { layout } };
  const rename: Operation = { type: "setElementProps", elementId: "other", props: { name: "New name" } };

  it.each<[string, Operation]>([
    ["crop", { type: "setElementProps", elementId: "photo", props: { crop } }],
    ["resize", { type: "setElementProps", elementId: "photo", props: { frame: { ...frame, cx: points(60) } } }],
    ["delete", { type: "deleteElement", elementId: "photo" }],
    ["move to another slide", { type: "moveElement", elementId: "photo", slideId: "next", parentId: null, index: 0 }],
  ])("rejects the whole proposal when a %s would remove the layout", (_, edit) => {
    const editor = setup();
    const input = { baseVersion: 0, operations: [rename, edit] };
    const pending = editor.propose(input);
    expect(pending.preview).not.toBeNull();
    expect(editor.transact({ operations: [arrange] }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.propose(input).conflicts).toMatchObject([{ index: 1, code: "concurrent-edit" }]);
    expect(editor.accept(pending).ok).toBe(false);
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(1);
  });

  it.each<[string, Operation]>([
    ["an unchanged frame", { type: "setElementProps", elementId: "photo", props: { frame } }],
    ["a layout-preserving crop", { type: "setElementProps", elementId: "photo", props: { crop }, preserveLayout: true }],
    ["a sibling reorder", { type: "moveElement", elementId: "photo", slideId: "s", parentId: null, index: 1 }],
    ["a crop outside the layout", { type: "setElementProps", elementId: "other", props: { crop } }],
  ])("keeps the layout when accepting %s", (_, edit) => {
    const editor = setup();
    const pending = editor.propose({ baseVersion: 0, operations: [rename, edit] });
    expect(editor.transact({ operations: [arrange] }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.accept(pending).ok).toBe(true);
    expect(editor.deck.slides[0]!.layout).toEqual(layout);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
  });

  // At the proposal's version the slide already had the layout, so the edit detaches the image there too.
  const resize: Operation = { type: "setElementProps", elementId: "photo", props: { frame: { ...frame, cx: points(60) } } };
  const both: FlowLayout = {
    ...layout,
    children: [
      { type: "element", elementId: "photo" },
      { type: "element", elementId: "other" },
    ],
  };

  it("merges an edit that detaches the image from a layout restored by an undo", () => {
    const editor = setup();
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: both } }] }).ok).toBe(true);
    const pending = editor.propose({ baseVersion: editor.version, operations: [resize] });
    // Detaching the other image and undoing it writes the same layout again.
    const other = editor.deck.slides[0]!.elements.find((el) => el.id === "other")!;
    const detach: Operation = {
      type: "setElementProps",
      elementId: "other",
      props: { frame: { ...other.frame, cx: other.frame.cx - points(10) } },
    };
    expect(editor.transact({ operations: [detach] }).ok).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck.slides[0]!.layout).toEqual(both);
    expect(editor.accept(pending).ok).toBe(true);
    expect(editor.deck.slides[0]!.layout).toEqual({ ...both, children: [{ type: "element", elementId: "other" }] });
  });

  it("protects the changed padding when detaching the last image would remove the layout", () => {
    const editor = setup();
    expect(editor.transact({ operations: [arrange] }).ok).toBe(true);
    const pending = editor.propose({ baseVersion: editor.version, operations: [rename, resize] });
    expect(
      editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: { ...layout, padding: points(10) } } }] }).ok,
    ).toBe(true);
    const current = editor.deck;
    expect(editor.accept(pending).ok).toBe(false);
    expect(editor.deck).toBe(current);
  });

  it("does not move a newly arranged sibling on top of a cropped image", () => {
    const deck = structuredClone(setup().deck);
    deck.slides[0]!.elements[1]!.frame.y = points(150);
    const editor = new Editor(deck, { deriveOperations: (d) => reflowSlide(d, "s") });
    expect(editor.transact({ operations: [arrange] }).ok).toBe(true);
    const input = { baseVersion: editor.version, operations: [{ type: "setElementProps" as const, elementId: "photo", props: { crop } }] };
    const pending = editor.propose(input);
    expect(pending.preview!.slides[0]!.elements[1]!.frame.y).toBe(points(150));
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: both } }] }).ok).toBe(true);
    const before = editor.deck;
    expect(before.slides[0]!.elements[1]!.frame.y).toBe(points(80));
    expect(editor.propose(input).conflicts).toMatchObject([{ index: 0, code: "concurrent-edit" }]);
    expect(editor.accept(pending).ok).toBe(false);
    expect(editor.deck).toBe(before);
  });

  it("protects a new fixed height on an image already in the layout", () => {
    const editor = setup();
    expect(editor.transact({ operations: [arrange] }).ok).toBe(true);
    const pending = editor.propose({
      baseVersion: editor.version,
      operations: [{ type: "setElementProps", elementId: "photo", props: { crop } }],
    });
    const fixed: FlowLayout = { ...layout, children: [{ type: "element", elementId: "photo", height: points(100) }] };
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: fixed } }] }).ok).toBe(true);
    expect(editor.accept(pending).ok).toBe(false);
    expect(editor.deck.slides[0]!.layout).toEqual(fixed);
  });

  it.each([false, true])("replays a layout-preserving resize before a manual reset after undo (unrelated edit %s)", (unrelated) => {
    const editor = setup();
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: both } }] }).ok).toBe(true);
    const original = editor.deck;
    const pending = editor.propose({
      baseVersion: editor.version,
      operations: [
        { type: "setElementProps", elementId: "photo", props: { frame: { ...frame, cx: points(60) } }, preserveLayout: true },
        { type: "setElementProps", elementId: "photo", props: { frame } },
      ],
    });
    expect(pending.preview!.slides[0]!.layout).toEqual({ ...both, children: [{ type: "element", elementId: "other" }] });
    expect(
      editor.transact({ operations: [{ type: "setElementProps", elementId: "other", props: { frame: { ...frame, cx: points(50) } } }] }).ok,
    ).toBe(true);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(original);
    if (unrelated) expect(editor.transact({ operations: [rename] }).ok).toBe(true);
    const before = editor.deck;
    expect(editor.accept(pending).ok).toBe(true);
    expect(editor.deck.slides[0]!.layout).toEqual(pending.preview!.slides[0]!.layout);
    expect(editor.deck.slides[0]!.elements[1]).toEqual(before.slides[0]!.elements[1]);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toStrictEqual(before);
  });

  it("rejects an edit that detaches the image from a layout it joined concurrently", () => {
    const editor = setup();
    const others: FlowLayout = { ...layout, children: [{ type: "element", elementId: "other" }] };
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: others } }] }).ok).toBe(true);
    const input = { baseVersion: editor.version, operations: [rename, resize] };
    const pending = editor.propose(input);
    expect(editor.transact({ operations: [{ type: "setSlideProps", slideId: "s", props: { layout: both } }] }).ok).toBe(true);
    expect(editor.propose(input).conflicts).toMatchObject([{ index: 1, code: "concurrent-edit" }]);
    expect(editor.accept(pending).ok).toBe(false);
  });
});
