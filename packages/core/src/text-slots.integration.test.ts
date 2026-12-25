import {
  type CustomElement,
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createSlide,
  createTextBody,
  createTextRun,
  customRenderSource,
  Editor,
  getTextBody,
  insertText,
  mapTextStyle,
  migrateDeck,
  type Operation,
  resizeGroup,
  SCHEMA_VERSION,
  setParagraphStyle,
  setPlainText,
  setTextStyle,
  validateDeck,
  withColorAlpha,
} from "@ptica/core/engine";
import { expect, it } from "vitest";

function sample() {
  const deck = createEmptyDeck();
  const body = () => createTextBody([createParagraph([createTextRun("本文")])]);
  const element: CustomElement = {
    type: "custom",
    id: "card",
    name: "カード",
    role: "none",
    description: "",
    frame: createFrame(0, 0, 1000000, 1000000),
    extension: "test:slots",
    dataVersion: 1,
    data: {},
    references: { assets: {}, elements: {} },
    textSlots: { title: body(), body: body() },
  };
  deck.slides.push(createSlide("s", [element]));
  return deck;
}
it("拡張を登録しなくても共通本文を編集でき、セルとの二重指定や存在しない領域を拒否する", () => {
  const editor = new Editor(sample());
  expect(editor.transact({ operations: setPlainText(editor.deck, { elementId: "card", textSlot: "title" }, "変更") }).ok).toBe(true);
  expect(getTextBody(editor.deck, "card", undefined, "body").paragraphs[0]!.inlines[0]).toMatchObject({ text: "本文" });
  const before = editor.deck;
  expect(
    editor.transact({ operations: [{ type: "formatText", elementId: "card", textSlot: "missing", from: 0, to: 1, style: { bold: true } }] })
      .ok,
  ).toBe(false);
  expect(
    editor.transact({
      operations: [{ type: "formatText", elementId: "card", textSlot: "title", cellId: "cell", from: 0, to: 1, style: { bold: true } }],
    }).ok,
  ).toBe(false);
  expect(editor.deck).toBe(before);
});
it("conflicts on edits to different text slots of an element, and on an edit to an element deleted concurrently", () => {
  const editor = new Editor(sample());
  const operations = setPlainText(editor.deck, { elementId: "card", textSlot: "title" }, "提案");
  editor.transact({ operations: setPlainText(editor.deck, { elementId: "card", textSlot: "body" }, "人間") });
  expect(editor.propose({ baseVersion: 0, operations }).conflicts.map((c) => c.target)).toEqual(["element:card"]);
  const version = editor.version;
  const edit = setPlainText(editor.deck, { elementId: "card", textSlot: "title" }, "消えた本文");
  editor.transact({ operations: [{ type: "deleteElement", elementId: "card" }] });
  expect(editor.propose({ baseVersion: version, operations: edit }).conflicts.map((c) => c.code)).toEqual(["target-deleted"]);
});
it("applies a stale edit to a text slot as written when nobody changed the element, and undo keeps the slot", () => {
  const editor = new Editor(sample());
  const operations = setTextStyle(editor.deck, { elementId: "card", textSlot: "title", from: 1, to: 2 }, { bold: true });
  editor.transact({ operations: [{ type: "setSlideProps", slideId: editor.deck.slides[0]!.id, props: { notes: "メモ" } }] });
  const proposal = editor.propose({ baseVersion: 0, operations });
  expect(proposal.conflicts).toEqual([]);
  const before = editor.deck;
  expect(editor.accept(proposal).ok).toBe(true);
  expect(getTextBody(editor.deck, "card", undefined, "title").paragraphs[0]!.inlines.at(-1)!.style.bold).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
});
it("複数領域の文字・書式・段落・本文操作を混ぜても全Undo/Redoが一致する", () => {
  const editor = new Editor(sample());
  const states = [editor.deck];
  let seed = 19;
  for (let i = 0; i < 80; i++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const textSlot = seed & 1 ? "title" : "body";
    const target = { elementId: "card", textSlot };
    let operations: Operation[];
    switch ((seed >>> 8) % 4) {
      case 0:
        operations = insertText(editor.deck, { elementId: "card", textSlot }, 0, String(i));
        break;
      case 1:
        operations = setTextStyle(editor.deck, target, { size: 1800 + i * 10 });
        break;
      case 2:
        operations = setParagraphStyle(editor.deck, target, { spaceAfter: { kind: "points", value: i + 1 } });
        break;
      default:
        operations = [{ type: "setTextBodyProps", ...target, props: { insets: { left: i + 1, right: 0, top: 0, bottom: 0 } } }];
    }
    expect(editor.transact({ operations }).ok).toBe(true);
    states.push(editor.deck);
  }
  for (let i = states.length - 2; i >= 0; i--) {
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(states[i]);
  }
  for (const state of states.slice(1)) {
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(state);
  }
});
it("v4から入力を変えずに移行し、旧版に新しい本文領域を混入させない", () => {
  const old = { ...createEmptyDeck(), schemaVersion: 4 };
  const before = JSON.stringify(old);
  expect(migrateDeck(old).schemaVersion).toBe(SCHEMA_VERSION);
  expect(JSON.stringify(old)).toBe(before);
  expect(() => migrateDeck({ ...sample(), schemaVersion: 4 })).toThrow(/Legacy/);
  expect(validateDeck(sample())).toEqual([]);
});

it("本文と画像箇条書きの変更で代替画像の鮮度を更新する", () => {
  const deck = sample();
  const element = deck.slides[0]!.elements[0] as CustomElement;
  const before = customRenderSource(element, deck, "1");
  const editor = new Editor(deck);
  editor.transact({ operations: setPlainText(editor.deck, { elementId: "card", textSlot: "title" }, "変更") });
  expect(customRenderSource(editor.deck.slides[0]!.elements[0] as CustomElement, editor.deck, "1")).not.toBe(before);
  element.textSlots!.title!.paragraphs[0]!.bullet = { kind: "image", assetId: "bullet", size: 100000 };
  deck.assets.push({ id: "bullet", kind: "image", mimeType: "image/png", uri: "first.png", pixelWidth: 10, pixelHeight: 10 });
  const withImage = customRenderSource(element, deck, "1");
  deck.assets[0]!.uri = "second.png";
  expect(customRenderSource(element, deck, "1")).not.toBe(withImage);
});

it("グループ拡縮で名前付き本文の文字・余白・段落も拡縮し、Undo/Redoで復元する", () => {
  const deck = sample();
  const card = deck.slides[0]!.elements[0]!;
  deck.slides[0]!.elements = [createGroup("group", [card])];
  const editor = new Editor(deck),
    before = editor.deck;
  const frame = before.slides[0]!.elements[0]!.frame;
  expect(editor.transact({ operations: resizeGroup(editor.deck, "group", "se", frame.cx, frame.cy) }).ok).toBe(true);
  for (const slot of ["title", "body"]) {
    const original = getTextBody(before, "card", undefined, slot);
    const resized = getTextBody(editor.deck, "card", undefined, slot);
    expect(resized.paragraphs[0]!.inlines[0]!.style.size).toBe(original.paragraphs[0]!.inlines[0]!.style.size * 2);
    expect(resized.paragraphs[0]!.endStyle.size).toBe(original.paragraphs[0]!.endStyle.size * 2);
    expect(resized.insets.left).toBe(original.insets.left * 2);
  }
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

it("色の部分変更でも名前付き本文の対象を保ち、他の領域を変えずUndoできる", () => {
  const editor = new Editor(sample());
  const before = editor.deck;
  const target = { elementId: "card", textSlot: "title" };
  const color = getTextBody(before, "card", undefined, "title").paragraphs[0]!.inlines[0]!.style.color;
  expect(
    editor.transact({ operations: mapTextStyle(editor.deck, target, ({ color }) => ({ color: withColorAlpha(color, 30000) })) }).ok,
  ).toBe(true);
  const title = getTextBody(editor.deck, "card", undefined, "title").paragraphs[0]!;
  expect(title.inlines[0]!.style.color).toEqual({ ...color, alpha: 30000 });
  expect(title.endStyle.color.alpha).toBe(30000);
  expect(getTextBody(editor.deck, "card", undefined, "body")).toEqual(getTextBody(before, "card", undefined, "body"));
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});
