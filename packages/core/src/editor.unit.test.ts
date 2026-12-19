import {
  createEmptyDeck,
  createFrame,
  createGroup,
  createParagraph,
  createShape,
  createSlide,
  createTextBody,
  createTextBox,
  createTextRun,
  type Deck,
  Editor,
  type Operation,
} from "@ptica/core";
import { describe, expect, it } from "vitest";

function sampleDeck(): Deck {
  const deck = createEmptyDeck();
  deck.slides.push(
    createSlide("s1", [
      createTextBox("title", createFrame(0, 0, 1000, 200), createTextBody([createParagraph([createTextRun("Hello world")])])),
      createShape("a", "rect", createFrame(0, 300, 100, 100)),
      createShape("b", "ellipse", createFrame(500, 400, 100, 100)),
      createGroup("g", [createShape("g1", "rect", createFrame(50, 600, 10, 10)), createShape("g2", "rect", createFrame(80, 650, 10, 10))]),
    ]),
    createSlide("s2"),
  );
  return deck;
}

describe("入力と履歴の独立性", () => {
  it("呼び出し元が操作と配列を変更しても Redo と載せ直しの内容を変えない", () => {
    const editor = new Editor(sampleDeck());
    const operations: Operation[] = [{ type: "setSlideProps", slideId: "s1", props: { notes: "確定" } }];
    expect(editor.transact({ operations }).ok).toBe(true);
    (operations[0] as Extract<Operation, { type: "setSlideProps" }>).props.notes = "変更";
    operations.length = 0;
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck.slides[0]!.notes).toBe("確定");
    const proposal = editor.propose({ baseVersion: 0, operations: [{ type: "setSlideProps", slideId: "s1", props: { notes: "提案" } }] });
    expect(proposal.conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
  });

  it("初期文書と挿入要素をコピーし、公開した版を変更から保護する", () => {
    const deck = sampleDeck();
    const editor = new Editor(deck);
    deck.slides[0]!.notes = "外部の変更";
    expect(editor.deck.slides[0]!.notes).toBe("");
    const element = createShape("new", "rect", createFrame(0, 0, 100, 100));
    editor.transact({ operations: [{ type: "insertElement", slideId: "s1", parentId: null, index: 0, element }] });
    element.frame.x = 999;
    expect(editor.deck.slides[0]!.elements[0]!.frame.x).toBe(0);
    expect(() => {
      editor.deck.slides[0]!.elements[0]!.frame.x = 999;
    }).toThrow(TypeError);
    expect(Object.isFrozen(element)).toBe(false);
  });

  it("提案後に入力が変更されても、承認時の載せ直しには元の内容を使う", () => {
    const editor = new Editor(sampleDeck());
    const operations: Operation[] = [{ type: "setSlideProps", slideId: "s1", props: { notes: "提案" } }];
    const proposal = editor.propose({ baseVersion: 0, operations });
    operations.length = 0;
    editor.transact({ operations: [{ type: "setSlideProps", slideId: "s2", props: { notes: "人間" } }] });
    expect(editor.accept(proposal).ok).toBe(true);
    expect(editor.deck.slides[0]!.notes).toBe("提案");
    expect(() => {
      proposal.operations!.length = 0;
    }).toThrow(TypeError);
  });
});
