// @vitest-environment happy-dom
// 入力イベントを合成して、Operation への変換と、IME の変換中・確定の扱いを確かめる。
// tests/browser/text/ime-check.tsもChromiumによる模擬であり、実際のOSのIME操作は別に確認する。

import { getTextBody, locateElement } from "@ptica/extension-office/app-api";
import {
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextBody,
  createTextBox,
  createTextRun,
  Editor,
  type ShapeElement,
} from "@ptica/extension-office/model";
import { renderSlide } from "@ptica/renderer";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { TextEditing, type TextEditingLabels } from "./index.ts";
import type { TextEditingKey } from "./text-editing.ts";

const labels: TextEditingLabels = {
  typing: "Typing",
  textFormat: "Text format",
  paragraphFormat: "Paragraph format",
  listLevel: "List level",
};

const KEYS: Record<string, TextEditingKey> = {
  Tab: "indent",
  "Shift+Tab": "outdent",
  "Ctrl+]": "levelDown",
  "Ctrl+[": "levelUp",
  "Ctrl+b": "bold",
  "Ctrl+i": "italic",
  "Ctrl+u": "underline",
  "Ctrl+z": "undo",
  "Ctrl+y": "redo",
  Escape: "finish",
};
const keyOf = (e: KeyboardEvent) =>
  e.altKey ? undefined : KEYS[`${e.ctrlKey || e.metaKey ? "Ctrl+" : ""}${e.shiftKey ? "Shift+" : ""}${e.key}`];

let editor: Editor;
let session: TextEditing;
let renders = 0;

/** What a host does: it draws the changed document and attaches the text again, but not while busy. */
function render() {
  if (session.busy) return;
  renders++;
  const { held } = session;
  const slide = renderSlide(editor.deck, editor.deck.slides[0]!, { document }).element;
  document.body.replaceChildren(slide);
  session.attach(slide.querySelector<HTMLElement>(".cx-text")!, held);
}

const root = () => document.querySelector<HTMLElement>(".cx-text")!;
const text = () =>
  (locateElement(editor.deck, "t")!.element as ShapeElement)
    .text!.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "<br>")).join(""))
    .join("\n");

function input(inputType: string, data: string | null = null, init: Partial<InputEventInit> = {}) {
  const e = new InputEvent("beforeinput", { inputType, data, bubbles: true, cancelable: true, ...init });
  root().dispatchEvent(e);
  return e;
}

function composition(type: string, data = "") {
  // happy-dom の CompositionEvent は data を持たないので、イベントに付けて送る。
  const e = new CompositionEvent(type, { data, bubbles: true });
  Object.defineProperty(e, "data", { value: data });
  root().dispatchEvent(e);
}

beforeEach(() => {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s", [createTextBox("t", createFrame(0, 0, 1000, 500), createTextBody([createParagraph([createTextRun("あいう")])]))]),
  );
  editor = new Editor(deck);
  session = new TextEditing({ labels, keyOf, editor, elementId: "t", selection: { anchor: 3, focus: 3 }, onSettled: render });
  editor.subscribe((event) => {
    session.documentChanged(event);
    render();
  });
  renders = 0;
  render();
  session.focus();
});

describe("TextEditing", () => {
  describe("beforeinputを伴わないホストのクリップボード操作", () => {
    const clipboard = (type: string, data = new DataTransfer()) => {
      const event = new ClipboardEvent(type, { clipboardData: data, bubbles: true, cancelable: true });
      root().dispatchEvent(event);
      return event;
    };
    it("pasteだけでも選択範囲を置換し、改行・Undo/Redoを文書へ反映する", () => {
      session.selection = { anchor: 1, focus: 2 };
      render();
      const before = editor.deck;
      const data = new DataTransfer();
      data.setData("text/plain", "甲\r\n乙");
      expect(clipboard("paste", data).defaultPrevented).toBe(true);
      expect(text()).toBe("あ甲\n乙う");
      expect(session.selection).toEqual({ anchor: 4, focus: 4 });
      const after = editor.deck;
      editor.undo();
      expect(editor.deck).toEqual(before);
      editor.redo();
      expect(editor.deck).toEqual(after);
    });
    it("cutだけでも逆向きの選択範囲をコピーして削除し、1回のUndoで戻せる", () => {
      session.selection = { anchor: 3, focus: 1 };
      render();
      const before = editor.deck;
      const data = new DataTransfer();
      expect(clipboard("cut", data).defaultPrevented).toBe(true);
      expect(data.getData("text/plain")).toBe("いう");
      expect(text()).toBe("あ");
      editor.undo();
      expect(editor.deck).toEqual(before);
    });
    it("HTMLのみの貼り付けも書式と箇条書きを保ち、Undo・コピーに反映する", () => {
      session.selection = { anchor: 0, focus: 3 };
      render();
      const before = editor.deck,
        data = new DataTransfer();
      data.setData("text/html", '<ul><li><b style="color:#123456">太字</b></li><li>次</li></ul>');
      clipboard("paste", data);
      expect(text()).toBe("太字\n次");
      const body = getTextBody(editor.deck, "t");
      expect(body.paragraphs[0]!.bullet.kind).toBe("char");
      expect(body.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
      session.selection = { anchor: 0, focus: 4 };
      render();
      const copied = new DataTransfer();
      clipboard("copy", copied);
      expect(copied.getData("text/plain")).toBe("太字\n次");
      expect(copied.getData("text/html")).toContain("#123456");
      editor.undo();
      expect(editor.deck).toEqual(before);
    });
    it("pastes the words that a spreadsheet copies with a picture of them", () => {
      const data = new DataTransfer();
      data.setData("text/html", "<table><tr><td>売上</td><td>120</td></tr></table>");
      data.setData("text/plain", "売上\t120");
      data.items.add(new File(["picture"], "cells.png", { type: "image/png" }));
      expect(clipboard("paste", data).defaultPrevented).toBe(true);
      expect(text()).toContain("売上");
      expect(text()).toContain("120");
    });
    it("画像の貼り付けは利用側へ渡し、文字を消さない", () => {
      const data = new DataTransfer();
      data.items.add(new File(["画像"], "image.png", { type: "image/png" }));
      data.setData("text/plain", "画像の説明");
      expect(clipboard("paste", data).defaultPrevented).toBe(false);
      expect(text()).toBe("あいう");
    });
    it("IME変換中の貼り付けと切り取りは横取りせず、イベントだけでは文書を変更しない", () => {
      composition("compositionstart");
      const before = editor.deck;
      const data = new DataTransfer();
      data.setData("text/plain", "貼り付け");
      expect(clipboard("paste", data).defaultPrevented).toBe(false);
      expect(clipboard("cut", data).defaultPrevented).toBe(false);
      expect(editor.deck).toBe(before);
    });
  });
  describe("Tabによる箇条書きの階層変更", () => {
    const key = (init: KeyboardEventInit = {}) => {
      const e = new KeyboardEvent("keydown", { key: "Tab", bubbles: true, cancelable: true, ...init });
      root().dispatchEvent(e);
      return e;
    };
    const at = (anchor: number, focus = anchor) => {
      session.selection = { anchor, focus };
      render();
    };
    const p = () => getTextBody(editor.deck, "t").paragraphs;
    const bullet = () => session.formatParagraph({ bullet: { kind: "char", char: "•", size: 100000 } });

    it("段落先頭のTab/Shift+Tabで移動し、選択・本文・Undoの単位を保つ", () => {
      bullet();
      at(0);
      const before = editor.deck;
      expect(key().defaultPrevented).toBe(true);
      expect(p()[0]!.level).toBe(1);
      expect(session.selection).toEqual({ anchor: 0, focus: 0 });
      const after = editor.deck;
      editor.undo();
      expect(editor.deck).toEqual(before);
      editor.redo();
      expect(editor.deck).toEqual(after);
      expect(key({ shiftKey: true }).defaultPrevented).toBe(true);
      expect(editor.deck).toEqual(before);
      expect(text()).toBe("あいう");
    });

    it("複数段落選択を保ち、末尾境界の次段落は変更しない", () => {
      at(0, 3);
      input("insertFromPaste", "甲\n乙\n丙");
      at(0, 5);
      bullet();
      at(0, 4);
      expect(key().defaultPrevented).toBe(true);
      expect(p().map((q) => q.level)).toEqual([1, 1, 0]);
      expect(session.selection).toEqual({ anchor: 0, focus: 4 });
    });

    it("上下限ではフォーカスを外さず、不要な履歴を追加しない", () => {
      bullet();
      at(0);
      const first = editor.deck;
      expect(key({ shiftKey: true }).defaultPrevented).toBe(true);
      expect(editor.deck).toBe(first);
      for (let i = 0; i < 8; i++) key();
      expect(p()[0]!.level).toBe(8);
      const last = editor.deck;
      expect(key().defaultPrevented).toBe(true);
      expect(editor.deck).toBe(last);
      editor.undo();
      expect(p()[0]!.level).toBe(7);
    });

    it("通常段落・本文途中にはタブを挿入し、修飾付きTab・IME変換中は横取りしない", () => {
      at(0);
      expect(key().defaultPrevented).toBe(true);
      expect(text()).toBe("\tあいう");
      editor.undo();
      bullet();
      at(1);
      expect(key().defaultPrevented).toBe(true);
      expect(text()).toBe("あ\tいう");
      editor.undo();
      at(0);
      for (const init of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }, { isComposing: true }, { keyCode: 229 }])
        expect(key(init).defaultPrevented).toBe(false);
      composition("compositionstart");
      expect(key().defaultPrevented).toBe(false);
      expect(p()[0]!.level).toBe(0);
    });
  });

  it.each(["a text box", "a table cell"])(
    "changes the level of a list with Ctrl+] and Ctrl+[ from anywhere in the paragraph of %s",
    (place) => {
      if (place === "a table cell") {
        session.detach();
        const deck = createEmptyDeck();
        const table = createTable("table", createFrame(0, 0, 3000000, 1500000), 1, 2);
        deck.slides.push(createSlide("s", [table]));
        editor = new Editor(deck);
        session = new TextEditing({ labels, keyOf, editor, elementId: "table", cellId: table.cells[0]!.id });
        editor.subscribe(render);
        render();
        input("insertText", "abc");
      }
      const level = (key: string) => {
        const event = new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true, cancelable: true });
        root().dispatchEvent(event);
        expect(event.defaultPrevented).toBe(true);
        return getTextBody(editor.deck, session.elementId, session.cellId).paragraphs[0]!.level;
      };
      session.selection = { anchor: 1, focus: 1 };
      render();
      expect(level("]")).toBe(0);
      session.formatParagraph({ bullet: { kind: "char", char: "•", size: 100000 } });
      expect(["]", "]", "[", "[", "["].map(level)).toEqual([1, 2, 1, 0, 0]);
      expect(session.selection).toEqual({ anchor: 1, focus: 1 });
    },
  );

  describe("文頭の箇条書き入力", () => {
    const paragraphs = () => getTextBody(editor.deck, session.elementId, session.cellId).paragraphs;
    const replace = (value: string) => {
      session.selection = { anchor: 0, focus: text().length };
      input("insertFromPaste", value);
    };

    it.each(["*", "-", "1.", "12.", "32767."])("%s に半角スペースを続けると段落書式に変換し、一度でUndo/Redoできる", (prefix) => {
      replace(prefix);
      const before = editor.deck;
      input("insertText", " ");
      expect(text()).toBe("");
      expect(paragraphs()[0]!.bullet).toEqual(
        prefix.endsWith(".")
          ? { kind: "number", scheme: "arabicPeriod", startAt: Number(prefix.slice(0, -1)), restart: true }
          : { kind: "char", char: "•", size: 100000, font: { kind: "name", value: "Arial" } },
      );
      const hanging = prefix.endsWith(".") ? 342900 : 285750;
      expect(paragraphs()[0]).toMatchObject({ marginLeft: hanging, indent: -hanging });
      expect(session.selection).toEqual({ anchor: 0, focus: 0 });
      const after = editor.deck;
      editor.undo();
      expect(editor.deck).toEqual(before);
      editor.redo();
      expect(editor.deck).toEqual(after);
      input("insertText", "本文");
      expect(text()).toBe("本文");
      editor.undo();
      expect(editor.deck).toEqual(after);
    });

    it.each(["本文-", " -", "0.", "01.", "32768.", "123456.", "1)", "１．", "--", "-"])(
      "文頭以外・対象外の記号・全角スペースは変換しない: %s",
      (prefix) => {
        replace(prefix);
        input("insertText", prefix === "-" ? "　" : " ");
        expect(paragraphs()[0]!.bullet.kind).toBe("none");
      },
    );

    it("後続段落を変えず、既存の本文・書式を保持し、2段落目でも変換する", () => {
      replace("前\n-本文\n後");
      session.selection = { anchor: 3, focus: 3 };
      session.format({ bold: true });
      input("insertText", " ");
      expect(text()).toBe("前\n本文\n後");
      expect(paragraphs().map((p) => p.bullet.kind)).toEqual(["none", "char", "none"]);
      expect(session.selection).toEqual({ anchor: 2, focus: 2 });
      input("insertText", "太字");
      expect(paragraphs()[1]!.inlines[0]!.style.bold).toBe(true);
    });

    it("Enterで次項を継続し、空項のEnterは終了する。Shift+Enterは同じ項内の改行", () => {
      replace("1.");
      input("insertText", " ");
      input("insertText", "最初");
      input("insertLineBreak");
      input("insertText", "続き");
      expect(paragraphs()).toHaveLength(1);
      input("insertParagraph");
      expect(paragraphs().map((p) => p.bullet.kind)).toEqual(["number", "number"]);
      expect([...root().querySelectorAll(".cx-bullet")].map((n) => n.textContent)).toEqual(["1.", "2."]);
      const before = editor.deck;
      input("insertParagraph");
      expect(paragraphs().map((p) => p.bullet.kind)).toEqual(["number", "none"]);
      expect(paragraphs()[1]).toMatchObject({ marginLeft: 0, indent: 0, level: 0 });
      expect(text()).toBe("最初<br>続き\n");
      editor.undo();
      expect(editor.deck).toEqual(before);
    });

    it("項目先頭のBackspaceは本文や前段落を消さずに箇条書きを解除する", () => {
      replace("前\n*本文\n後");
      session.selection = { anchor: 3, focus: 3 };
      input("insertText", " ");
      const before = editor.deck;
      // Home直後など、DOMの移動にselectionchangeの通知が追いついていない場合。
      session.selection = { anchor: 4, focus: 4 };
      root().dispatchEvent(new KeyboardEvent("keydown", { key: "Backspace", bubbles: true, cancelable: true }));
      expect(text()).toBe("前\n本文\n後");
      expect(paragraphs().map((p) => p.bullet.kind)).toEqual(["none", "none", "none"]);
      expect(paragraphs()[1]).toMatchObject({ marginLeft: 0, indent: 0, level: 0 });
      editor.undo();
      expect(editor.deck).toEqual(before);
    });

    it("貼り付け・置換・IME確定・選択範囲の置換では変換しない", async () => {
      for (const type of ["insertFromPaste", "insertFromDrop", "insertReplacementText"]) {
        replace("-");
        input(type, " ");
        expect(text()).toBe("- ");
        expect(paragraphs()[0]!.bullet.kind).toBe("none");
      }
      replace("-");
      composition("compositionstart");
      composition("compositionend", " ");
      await new Promise((r) => setTimeout(r, 0));
      expect(text()).toBe("- ");
      expect(paragraphs()[0]!.bullet.kind).toBe("none");
      replace("-X");
      session.selection = { anchor: 1, focus: 2 };
      input("insertText", " ");
      expect(text()).toBe("- ");
      expect(paragraphs()[0]!.bullet.kind).toBe("none");
      replace("-\n");
      session.selection = { anchor: 0, focus: 2 };
      input("insertLineBreak");
      input("insertText", "-");
      input("insertText", " ");
      expect(paragraphs()[0]!.bullet.kind).toBe("none");
    });

    it("既存の箇条書きでは記号を本文として入力する", () => {
      replace("-");
      session.formatParagraph({ bullet: { kind: "number", scheme: "romanLcPeriod", startAt: 3 } });
      input("insertText", " ");
      expect(text()).toBe("- ");
      expect(paragraphs()[0]!.bullet).toEqual({ kind: "number", scheme: "romanLcPeriod", startAt: 3 });
    });

    it("表セルでも同じ処理を使い、他のセルへ書式を波及させない", () => {
      session.detach();
      const deck = createEmptyDeck();
      const table = createTable("table", createFrame(0, 0, 3000000, 1500000), 1, 2);
      deck.slides.push(createSlide("s", [table]));
      editor = new Editor(deck);
      session = new TextEditing({ labels, keyOf, editor, elementId: "table", cellId: table.cells[0]!.id });
      editor.subscribe(render);
      render();
      input("insertText", "-");
      input("insertText", " ");
      input("insertText", "セル");
      expect(paragraphs()[0]!.bullet.kind).toBe("char");
      expect(paragraphs()[0]!.inlines[0]).toMatchObject({ text: "セル" });
      expect(getTextBody(editor.deck, "table", table.cells[1]!.id).paragraphs[0]!.bullet.kind).toBe("none");
    });
  });

  it("選択通知より先に書式キーを押してもDOMで選んだ文字に適用する", () => {
    const range = document.createRange();
    range.selectNodeContents(root());
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    session.selection = { anchor: 3, focus: 3 };
    root().dispatchEvent(new KeyboardEvent("keydown", { key: "b", ctrlKey: true, bubbles: true, cancelable: true }));
    const element = locateElement(editor.deck, "t")!.element as ShapeElement;
    expect(element.text!.paragraphs[0]!.inlines.every((i) => i.style.bold)).toBe(true);
  });
  it.each(["Control", "Meta"])("%sの書式・履歴キーをホストへ二重送信せず、別の修飾キーは渡す", (modifier) => {
    const forwarded: string[] = [];
    const onKey = (event: KeyboardEvent) => forwarded.push(event.key);
    window.addEventListener("keydown", onKey);
    try {
      for (const key of ["b", "i", "u", "z", "y"]) {
        const event = new KeyboardEvent("keydown", {
          key,
          ctrlKey: modifier === "Control",
          metaKey: modifier === "Meta",
          bubbles: true,
          cancelable: true,
        });
        root().dispatchEvent(event);
        expect(event.defaultPrevented).toBe(true);
      }
      expect(forwarded).toEqual([]);
      for (const key of ["b", "i", "u"]) {
        const event = new KeyboardEvent("keydown", {
          key,
          ctrlKey: modifier === "Control",
          metaKey: modifier === "Meta",
          shiftKey: true,
          bubbles: true,
          cancelable: true,
        });
        root().dispatchEvent(event);
        expect(event.defaultPrevented).toBe(false);
      }
      expect(forwarded).toEqual(["b", "i", "u"]);
    } finally {
      window.removeEventListener("keydown", onKey);
    }
  });
  it("turns typing, Enter, Shift+Enter and Backspace into operations, keeping the caret", () => {
    expect(input("insertText", "a").defaultPrevented).toBe(true);
    input("insertText", "b");
    expect(text()).toBe("あいうab");
    expect(session.selection).toEqual({ anchor: 5, focus: 5 });
    input("insertParagraph");
    input("insertLineBreak");
    input("insertText", "c");
    expect(text()).toBe("あいうab\n<br>c");
    input("deleteContentBackward");
    expect(text()).toBe("あいうab\n<br>");
    expect(root().contentEditable).toBe("true");
  });

  it("merges consecutive typing into one undo step, and undoes with Ctrl+Z", () => {
    input("insertText", "a");
    input("insertText", "b");
    root().dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
    expect(text()).toBe("あいう");
  });

  it("replaces the range at composition start with the committed text, without redrawing during composition", () => {
    vi.useFakeTimers();
    try {
      composition("compositionstart");
      // 変換中の入力はブラウザに任せる（止めない）。ここでは描き直しが起きないことを確かめる。
      expect(input("insertCompositionText", "かん", { isComposing: true }).defaultPrevented).toBe(false);
      expect(session.busy).toBe(true);
      const before = renders;
      composition("compositionend", "漢");
      expect(text()).toBe("あいう漢");
      expect(renders).toBe(before); // 確定の直後もまだ描き直さない
      vi.runAllTimers();
      expect(session.busy).toBe(false);
      expect(renders).toBe(before + 1);
      expect(session.selection).toEqual({ anchor: 4, focus: 4 });
    } finally {
      vi.useRealTimers();
    }
  });

  it("commits a composition where it started after a change made elsewhere moved the text", () => {
    vi.useFakeTimers();
    try {
      composition("compositionstart");
      input("insertCompositionText", "かん", { isComposing: true });
      const before = renders;
      const result = editor.transact({
        operations: [{ type: "replaceText", elementId: "t", from: 0, to: 0, paragraphs: [createParagraph([createTextRun("前")])] }],
        origin: "external",
      });
      expect(result.ok).toBe(true);
      expect(renders).toBe(before);
      composition("compositionend", "漢");
      expect(text()).toBe("前あいう漢");
      vi.runAllTimers();
      expect(session.selection).toEqual({ anchor: 5, focus: 5 });
    } finally {
      vi.useRealTimers();
    }
  });

  it("IME確定直後のEnterは、描き直す前のDOM範囲ではなく確定後の文書位置へ改段落を挿入する", () => {
    vi.useFakeTimers();
    try {
      const staleRange = document.getSelection()!.getRangeAt(0).cloneRange();
      composition("compositionstart");
      composition("compositionend", "漢字");
      const event = new InputEvent("beforeinput", { inputType: "insertParagraph", bubbles: true, cancelable: true });
      Object.defineProperty(event, "getTargetRanges", { value: () => [staleRange] });
      root().dispatchEvent(event);
      expect(text()).toBe("あいう漢字\n");
      vi.runAllTimers();
      expect(session.selection).toEqual({ anchor: 6, focus: 6 });
    } finally {
      vi.useRealTimers();
    }
  });

  it("does nothing when a composition is cancelled, and replaces the selection on reconversion", async () => {
    composition("compositionstart");
    composition("compositionend", "");
    expect(text()).toBe("あいう");
    expect(editor.version).toBe(0);
    await new Promise((r) => setTimeout(r, 0)); // 確定の直後の待ちが終わるまで

    // 再変換: 選択した「いう」が変換の対象になり、確定した文字列で置き換わる。
    session.selection = { anchor: 1, focus: 3 };
    render();
    composition("compositionstart", "いう");
    composition("compositionend", "言う");
    expect(text()).toBe("あ言う");
  });
});

describe("caret around hanging punctuation", () => {
  it("句点直後のIME確定後、再描画前のDOMの選択変更でカーソルを戻さない", () => {
    vi.useFakeTimers();
    try {
      input("insertText", "。");
      composition("compositionstart");
      composition("compositionend", "入力");
      // ブラウザが段落末マーカー内に変換文字を置く場合、このDOMは文書位置の計算対象外。
      const end = root().querySelector("[data-end]")!;
      end.textContent = "入力\u200b";
      document.getSelection()!.setBaseAndExtent(end.firstChild!, 2, end.firstChild!, 2);
      document.dispatchEvent(new Event("selectionchange"));
      expect(text()).toBe("あいう。入力");
      expect(session.selection).toEqual({ anchor: 6, focus: 6 });
      vi.runAllTimers();
      expect(session.selection).toEqual({ anchor: 6, focus: 6 });
    } finally {
      vi.useRealTimers();
    }
  });
  it("moves a caret placed inside a hanging mark to the position after it, so composed text is not squeezed", () => {
    input("insertText", "。続き");
    expect(text()).toBe("あいう。続き");
    // ブラウザが句読点の span の末尾にカーソルを置いた状態を作る。
    const mark = root().querySelector("[data-hang-mark]")!;
    document.getSelection()!.setBaseAndExtent(mark.firstChild!, 1, mark.firstChild!, 1);
    document.dispatchEvent(new Event("selectionchange"));
    const sel = document.getSelection()!;
    expect(sel.anchorNode!.parentElement!.closest("[data-hang-mark], [data-hang]")).toBeNull();
    expect(session.selection).toEqual({ anchor: 4, focus: 4 });
  });

  it("編集中は途中・末尾の句読点の幅を戻し、補助空白の幅を二重に足さない", () => {
    input("insertText", "。続き。");
    const marks = [...root().querySelectorAll<HTMLElement>("[data-hang-mark]")];
    expect(marks.map((m) => m.style.letterSpacing)).toEqual(["", ""]);
    expect(root().querySelector<HTMLElement>("[data-hang]")!.style.display).toBe("none");
  });
});

describe("keys handled on the document positions", () => {
  const key = (k: string, init: KeyboardEventInit = {}) => {
    const e = new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true, ...init });
    root().dispatchEvent(e);
    return e;
  };

  it.each(["eaVert", "vert270", "wordArtVertRtl"] as const)("縦書き%sの矢印キーは文字の進行方向へ移動する", (vertical) => {
    editor.transact({ operations: [{ type: "setTextBodyProps", elementId: "t", props: { vertical } }] });
    input("insertText", "𩸽。");
    const previous = vertical === "vert270" ? "ArrowDown" : "ArrowUp";
    const next = vertical === "vert270" ? "ArrowUp" : "ArrowDown";
    expect(key(previous).defaultPrevented).toBe(true);
    expect(session.selection).toEqual({ anchor: 5, focus: 5 });
    key(previous);
    expect(session.selection).toEqual({ anchor: 3, focus: 3 });
    key(next, { shiftKey: true });
    expect(session.selection).toEqual({ anchor: 3, focus: 5 });
    expect(key("ArrowLeft").defaultPrevented).toBe(false);
    key("Backspace");
    expect(text()).toBe("あいう。");
    expect(getTextBody(editor.deck, "t").vertical).toBe(vertical);
  });

  it.each([
    ["an emoji ZWJ sequence", "\u{1F468}\u200D\u{1F469}\u200D\u{1F467}"],
    ["a flag", "\u{1F1EF}\u{1F1F5}"],
    ["an ideographic variation sequence", "\u845B\u{E0100}"],
    ["a kana with a combining mark", "\u304B\u309A"],
    ["a keycap", "1\uFE0F\u20E3"],
    ["an emoji with a skin tone", "\u{1F44D}\u{1F3FD}"],
  ])("moves over and deletes %s as one character", (_, cluster) => {
    input("insertText", `${cluster}${cluster}`);
    const end = 3 + cluster.length * 2;
    expect(session.selection).toEqual({ anchor: end, focus: end });
    key("ArrowLeft");
    expect(session.selection).toEqual({ anchor: end - cluster.length, focus: end - cluster.length });
    key("ArrowRight", { shiftKey: true });
    expect(session.selection).toEqual({ anchor: end - cluster.length, focus: end });
    key("ArrowLeft");
    key("Backspace");
    expect(text()).toBe(`あいう${cluster}`);
    key("Delete");
    expect(text()).toBe("あいう");
    // Without a target range from the browser, an input event also deletes the whole cluster.
    input("insertText", cluster);
    input("deleteContentBackward");
    expect(text()).toBe("あいう");
    input("insertText", cluster);
    session.selection = { anchor: 3, focus: 3 };
    input("deleteContentForward");
    expect(text()).toBe("あいう");
  });

  it("moves and extends the caret with arrow keys, and deletes one character (a surrogate pair at once)", () => {
    input("insertText", "𩸽。");
    expect(text()).toBe("あいう𩸽。");
    expect(key("ArrowLeft").defaultPrevented).toBe(true);
    expect(session.selection).toEqual({ anchor: 5, focus: 5 });
    key("ArrowLeft");
    expect(session.selection).toEqual({ anchor: 3, focus: 3 }); // サロゲートペアは1文字として飛ぶ
    key("ArrowRight", { shiftKey: true });
    expect(session.selection).toEqual({ anchor: 3, focus: 5 });
    key("Backspace"); // 選択範囲を消す
    expect(text()).toBe("あいう。");
    key("Backspace");
    expect(text()).toBe("あい。");
    key("Delete");
    expect(text()).toBe("あい");
  });
});

it("空の段落の書式を保存してUndoでき、次の入力にも適用する", () => {
  session.selection = { anchor: 0, focus: 3 };
  input("deleteContentBackward");
  const empty = editor.deck;
  session.format({ size: 3600 });
  expect(getTextBody(editor.deck, "t").paragraphs[0]!.endStyle.size).toBe(3600);
  const formatted = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(empty);
  editor.redo();
  expect(editor.deck).toEqual(formatted);
  input("insertText", "あ");
  expect(getTextBody(editor.deck, "t").paragraphs[0]!.inlines[0]!.style.size).toBe(3600);
});

it("選択書式をUndoし、カーソル書式を次のIME確定に適用する", async () => {
  session.selection = { anchor: 0, focus: 2 };
  session.format({ bold: true });
  expect((locateElement(editor.deck, "t")!.element as ShapeElement).text!.paragraphs[0]!.inlines[0]!.style.bold).toBe(true);
  editor.undo();
  session.selection = { anchor: 3, focus: 3 };
  render();
  const version = editor.version;
  session.format({ italic: true, size: 2400 });
  expect(editor.version).toBe(version);
  composition("compositionstart");
  composition("compositionend", "漢字");
  await new Promise((r) => setTimeout(r, 5));
  const body = (locateElement(editor.deck, "t")!.element as ShapeElement).text!;
  expect(body.paragraphs[0]!.inlines.at(-1)!.style.italic).toBe(true);
  expect(body.paragraphs[0]!.inlines.at(-1)!.style.size).toBe(2400);
  editor.undo();
  expect(text()).toBe("あいう");
});

it("入力書式を段落内改行・改段落後にも引き継ぎ、CRLF貼り付けのカーソル位置を正規化する", () => {
  const before = editor.deck;
  session.format({ bold: true, fonts: { eastAsian: { kind: "name", value: "メイリオ" } } });
  input("insertLineBreak");
  input("insertText", "続き");
  input("insertParagraph");
  input("insertText", "次段落");
  const body = (locateElement(editor.deck, "t")!.element as ShapeElement).text!;
  expect(body.paragraphs[0]!.inlines.slice(1).every((i) => i.style.bold && i.style.fonts.eastAsian.value === "メイリオ")).toBe(true);
  expect(body.paragraphs[1]!.inlines[0]!.style.bold).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(before);
  input("insertFromPaste", "A\r\nB");
  expect(text()).toBe("あいうA\nB");
  expect(session.selection).toEqual({ anchor: 6, focus: 6 });
  input("insertText", "C");
  expect(text()).toBe("あいうA\nBC");
});

it("clears busy state when the edited element is deleted during IME composition", async () => {
  const settled = vi.fn();
  session.detach();
  session = new TextEditing({ labels, keyOf, editor, elementId: "t", onSettled: settled });
  session.attach(root());

  composition("compositionstart");
  expect(session.busy).toBe(true);
  expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "t" }] }).ok).toBe(true);

  expect(() => composition("compositionend", "確定")).not.toThrow();
  await new Promise((r) => setTimeout(r, 10));
  expect(session.busy).toBe(false);
  expect(settled).toHaveBeenCalledTimes(1);
});

it("cancels the pending settle timer when detached right after compositionend", async () => {
  const settled = vi.fn();
  session.detach();
  session = new TextEditing({ labels, keyOf, editor, elementId: "t", onSettled: settled });
  session.attach(root());

  composition("compositionstart");
  composition("compositionend", "漢字");
  expect(session.busy).toBe(true);
  session.detach();
  expect(session.busy).toBe(false);

  await new Promise((r) => setTimeout(r, 10));
  expect(settled).not.toHaveBeenCalled();
});

it("clamps stale composition ranges when concurrent edits shorten text and skips settle timer on sync detach", async () => {
  const settled = vi.fn();
  session.detach();
  session = new TextEditing({ labels, keyOf, editor, elementId: "t", onSettled: settled });
  session.attach(root());
  session.selection = { anchor: 3, focus: 3 };
  render();

  composition("compositionstart");
  // Replace entire text body via setElementProps (which bypasses replaceText remapping) with shorter text.
  expect(
    editor.transact({
      operations: [{ type: "setElementProps", elementId: "t", props: { text: createTextBody([createParagraph([createTextRun("x")])]) } }],
    }).ok,
  ).toBe(true);
  expect(() => composition("compositionend", "y")).not.toThrow();
  await new Promise((r) => setTimeout(r, 10));
  expect(session.busy).toBe(false);
  expect(text()).toBe("xy");

  // If a subscriber detaches synchronously during compositionend commit, no stale settle timer fires.
  settled.mockClear();
  const unsubscribe = editor.subscribe(() => {
    session.detach();
  });
  try {
    composition("compositionstart");
    composition("compositionend", "z");
    expect(session.busy).toBe(false);
    await new Promise((r) => setTimeout(r, 10));
    expect(settled).not.toHaveBeenCalled();
  } finally {
    unsubscribe();
  }
});

it("names each change in the history with the label for its kind", () => {
  const transact = vi.spyOn(editor, "transact");
  input("insertText", "え");
  session.selection = { anchor: 0, focus: 2 };
  render();
  session.format({ bold: true });
  session.formatParagraph({ bullet: { kind: "char", char: "•", size: 100000 } });
  session.selection = { anchor: 0, focus: 0 };
  render();
  root().dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true, cancelable: true }));
  expect(transact.mock.calls.map(([change]) => change.label)).toEqual(["Typing", "Text format", "Paragraph format", "List level"]);
});
