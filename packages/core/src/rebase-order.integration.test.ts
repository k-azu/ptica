// 提案の並び順の添字（挿入・移動の位置）の載せ直し。

import { createEmptyDeck, createFrame, createGroup, createShape, createSlide, Editor, type Operation } from "@ptica/core";
import { describe, expect, it } from "vitest";

const shape = (id: string) => createShape(id, "rect", createFrame(0, 0, 1000, 1000));

function setup(slides: string[], elements: string[] = []) {
  const deck = createEmptyDeck();
  for (const id of slides) deck.slides.push(createSlide(id, id === slides[0] ? elements.map(shape) : []));
  return new Editor(deck);
}

const slideIds = (editor: Editor) => editor.deck.slides.map((s) => s.id);
const elementIds = (editor: Editor) => editor.deck.slides[0]!.elements.map((e) => e.id);

function acceptStale(editor: Editor, baseVersion: number, operations: Operation[]) {
  const proposal = editor.propose({ baseVersion, operations });
  expect(proposal.conflicts).toEqual([]);
  expect(proposal.errors).toEqual([]);
  expect(editor.accept(proposal).ok).toBe(true);
}

describe("並び順の添字の載せ直し", () => {
  it("要素の挿入位置を、提案が見ていた直後の兄弟の前に保つ", () => {
    const editor = setup(["s"], ["a", "b"]);
    // ユーザーが最背面に要素を追加した。
    expect(
      editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 0, element: shape("u") }] }).ok,
    ).toBe(true);
    // 提案は a と b の間に入れる。添字1のままだと u と a の間になる。
    acceptStale(editor, 0, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("x") }]);
    expect(elementIds(editor)).toEqual(["u", "a", "x", "b"]);
  });

  it("rejects a slide insertion if a later slide crossed the gap even when the immediate neighbors stayed together", () => {
    const editor = setup(["a", "b", "c", "d"]);
    expect(editor.transact({ operations: [{ type: "moveSlide", slideId: "d", index: 0 }] }).ok).toBe(true);
    // Inserting between b and c would put x after d, which the proposal placed after x.
    const proposal = editor.propose({ baseVersion: 0, operations: [{ type: "insertSlide", index: 2, slide: createSlide("x") }] });
    expect(proposal.conflicts).toMatchObject([{ code: "concurrent-edit", target: "order:" }]);
    expect(editor.accept(proposal)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
    expect(slideIds(editor)).toEqual(["d", "a", "b", "c"]);
  });

  it("直後の兄弟が削除されていれば、その次の兄弟、なければ直前の兄弟の後ろに置く", () => {
    const editor = setup(["s"], ["a", "b", "c"]);
    expect(editor.transact({ operations: [{ type: "deleteElement", elementId: "b" }] }).ok).toBe(true);
    acceptStale(editor, 0, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("x") }]);
    expect(elementIds(editor)).toEqual(["a", "x", "c"]);

    const tail = setup(["s"], ["a", "b"]);
    expect(
      tail.transact({
        operations: [
          { type: "deleteElement", elementId: "b" },
          { type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("u") },
        ],
      }).ok,
    ).toBe(true);
    // b の前に入れる提案。b は消え、a の後ろにはユーザーの u が続くので、確定済みの u を先にする。
    acceptStale(tail, 0, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("x") }]);
    expect(elementIds(tail)).toEqual(["a", "u", "x"]);
  });

  it("末尾への追加は、同時に追加された要素の後ろに置く", () => {
    const editor = setup(["s"], ["a"]);
    expect(
      editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("u") }] }).ok,
    ).toBe(true);
    acceptStale(editor, 0, [{ type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("x") }]);
    expect(elementIds(editor)).toEqual(["a", "u", "x"]);
  });

  it("重なり順の移動とグループの中への移動も、提案内の先行する操作を反映して載せ直す", () => {
    const deck = createEmptyDeck();
    deck.slides.push(createSlide("s", [shape("a"), createGroup("g", [shape("g1"), shape("g2")]), shape("b")]));
    const editor = new Editor(deck);
    expect(
      editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: "g", index: 0, element: shape("u") }] }).ok,
    ).toBe(true);
    acceptStale(editor, 0, [
      // b をグループの g2 の前へ。続けて a を b の前（グループ内の添字1）へ。
      { type: "moveElement", elementId: "b", slideId: "s", parentId: "g", index: 1 },
      { type: "moveElement", elementId: "a", slideId: "s", parentId: "g", index: 1 },
    ]);
    const group = editor.deck.slides[0]!.elements[0]!;
    expect(group.type === "group" && group.children.map((c) => c.id)).toEqual(["u", "g1", "a", "b", "g2"]);
  });

  it("提案内の削除の後の添字も、提案が見ていた並びで解釈する", () => {
    const editor = setup(["s"], ["a", "b", "c"]);
    expect(
      editor.transact({ operations: [{ type: "insertElement", slideId: "s", parentId: null, index: 0, element: shape("u") }] }).ok,
    ).toBe(true);
    acceptStale(editor, 0, [
      { type: "deleteElement", elementId: "a" },
      // 提案の中では [b, c] の添字1、つまり c の前。
      { type: "insertElement", slideId: "s", parentId: null, index: 1, element: shape("x") },
    ]);
    expect(elementIds(editor)).toEqual(["u", "b", "x", "c"]);
  });
});
