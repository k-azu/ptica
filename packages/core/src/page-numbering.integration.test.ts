import {
  addSlide,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTemplateSet,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  deriveTextBoxLayout,
  duplicateSlide,
  Editor,
  insertTemplateLayout,
  isElementVisible,
  type Operation,
  pageNumberElement,
  setPageNumbering,
  setPlainText,
  setSlideNumberVisibility,
} from "@ptica/core/engine";
import { describe, expect, it, vi } from "vitest";

function setup() {
  const deck = createEmptyDeck();
  deck.slides = ["cover", "body", "last"].map((id) =>
    createSlide(id, [
      createTextBox(`${id}-text`, createFrame(0, 0, 1000000, 500000), createTextBody([createParagraph([createTextRun("本文")])])),
    ]),
  );
  return new Editor(deck);
}
const values = (deck: Deck) =>
  deck.slides.map((s) =>
    pageNumberElement(s)
      ?.text?.paragraphs[0]?.inlines.map((i) => (i.type === "text" ? i.text : ""))
      .join(""),
  );
const run = (editor: Editor, operations: Operation[]) => expect(editor.transact({ operations })).toMatchObject({ ok: true });

describe("ページ番号", () => {
  it("非表示の表紙も数え、開始0で本文を1にする。無効化しても位置と表示設定を保持する", () => {
    const e = setup(),
      original = e.deck;
    run(e, setPageNumbering(e.deck, { enabled: true, hideFirst: true }));
    expect(values(e.deck)).toEqual(["1", "2", "3"]);
    expect(e.deck.slides.map((s) => isElementVisible(e.deck, s, pageNumberElement(s)!))).toEqual([false, true, true]);
    run(e, setPageNumbering(e.deck, { enabled: true, start: 0 }));
    expect(values(e.deck)).toEqual(["0", "1", "2"]);
    const slot = pageNumberElement(e.deck.slides[1]!)!;
    run(e, [{ type: "setElementProps", elementId: slot.id, props: { frame: { ...slot.frame, x: 123456 } } }]);
    run(e, setPageNumbering(e.deck, { enabled: false }));
    expect(isElementVisible(e.deck, e.deck.slides[1]!, pageNumberElement(e.deck.slides[1]!)!)).toBe(false);
    run(e, setPageNumbering(e.deck, { enabled: true }));
    expect(pageNumberElement(e.deck.slides[1]!)!.frame.x).toBe(123456);
    const final = e.deck;
    while (e.canUndo) expect(e.undo()?.ok).toBe(true);
    expect(e.deck).toEqual(original);
    while (e.canRedo) expect(e.redo()?.ok).toBe(true);
    expect(e.deck).toEqual(final);
  });

  it("追加・削除・複製・並べ替えと同じUndoで再採番し、本文は参照を保持する", () => {
    const e = setup();
    run(e, setPageNumbering(e.deck, { enabled: true, start: 0, hideFirst: true }));
    const before = e.deck;
    run(e, [{ type: "moveSlide", slideId: "body", index: 0 }]);
    expect(values(e.deck)).toEqual(["0", "1", "2"]);
    expect(e.deck.slides[0]!.elements[0]).toBe(before.slides[1]!.elements[0]);
    expect(e.undo()?.ok).toBe(true);
    expect(e.deck).toEqual(before);
    run(e, addSlide(e.deck, "added", 1));
    expect(values(e.deck)).toEqual(["0", "1", "2", "3"]);
    run(e, duplicateSlide(e.deck, "body"));
    expect(values(e.deck)).toEqual(["0", "1", "2", "3", "4"]);
    run(e, [{ type: "deleteSlide", slideId: "cover" }]);
    expect(values(e.deck)).toEqual(["0", "1", "2", "3"]);
    expect(e.undo()?.ok).toBe(true);
    expect(values(e.deck)).toEqual(["0", "1", "2", "3", "4"]);
  });

  it("番号の直接入力を拒否し、書式変更のUndoと明示的な通常文字への変換を許す", () => {
    const e = setup();
    run(e, setPageNumbering(e.deck, { enabled: true }));
    const before = e.deck,
      slot = pageNumberElement(before.slides[0]!)!;
    expect(e.transact({ operations: setPlainText(e.deck, { elementId: slot.id }, "勝手な番号") })).toMatchObject({
      ok: false,
      errors: [{ code: "page-number-text" }],
    });
    run(e, [{ type: "formatText", elementId: slot.id, from: 0, to: 1, style: { bold: true } }]);
    expect(e.undo()?.ok).toBe(true);
    expect(e.deck).toEqual(before);
    run(e, [{ type: "setElementProps", elementId: slot.id, props: { pageNumber: null } }]);
    run(e, setPlainText(e.deck, { elementId: slot.id }, "静的な文字"));
    expect(pageNumberElement(e.deck.slides[0]!)).toBeUndefined();
  });

  it("番号変更だけでは本文の配置・文字の計測を行わない", () => {
    const e = setup();
    run(e, setPageNumbering(e.deck, { enabled: true }));
    run(e, [
      {
        type: "setSlideProps",
        slideId: "body",
        props: { layout: { type: "rows", gap: 0, padding: 0, children: [{ type: "element", elementId: "body-text" }] } },
      },
    ]);
    const measure = vi.fn(() => ({ width: 100, height: 100 }));
    const editor = new Editor(e.deck, { deriveOperations: (deck, changes) => deriveTextBoxLayout(deck, changes, measure) });
    run(editor, setPageNumbering(editor.deck, { enabled: true, start: 5 }));
    run(editor, [{ type: "moveSlide", slideId: "last", index: 0 }]);
    run(editor, [{ type: "deleteSlide", slideId: "cover" }]);
    run(editor, addSlide(editor.deck, "empty", 0));
    expect(measure).not.toHaveBeenCalled();
  });

  it("レイアウトの位置・書式・非表示を保存し、挿入先で採番する", () => {
    const e = setup();
    run(e, setPageNumbering(e.deck, { enabled: true, start: 0, hideFirst: true }));
    const set = createTemplateSet(e.deck, "セット", [
      { slideId: "body", name: "本文" },
      { slideId: "cover", name: "表紙" },
    ]);
    expect(values(set.deck)).toEqual(["0", "1"]);
    run(e, insertTemplateLayout(e.deck, set, "body", "new", 3).operations);
    expect(values(e.deck)).toEqual(["0", "1", "2", "3"]);
    expect(pageNumberElement(e.deck.slides[3]!)!.frame).toEqual(pageNumberElement(set.deck.slides[0]!)!.frame);
    run(e, setSlideNumberVisibility(e.deck, "new", false));
    expect(isElementVisible(e.deck, e.deck.slides[3]!, pageNumberElement(e.deck.slides[3]!)!)).toBe(false);
  });

  it("長いIDの共通接頭辞があっても番号枠のIDが衝突しない", () => {
    const deck = createEmptyDeck();
    deck.slides = [createSlide(`${"s".repeat(100)}a`), createSlide(`${"s".repeat(100)}b`)];
    const e = new Editor(deck);
    run(e, setPageNumbering(e.deck, { enabled: true }));
    expect(new Set(e.deck.slides.map((s) => pageNumberElement(s)!.id)).size).toBe(2);
  });
});
