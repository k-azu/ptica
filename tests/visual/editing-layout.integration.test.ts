import { assert, expect, it } from "vitest";
import { Editor, type TextBody } from "../../packages/extension-office/src/model.ts";
import { exportPptx, importPptx } from "../../packages/extension-office/src/pptx.ts";
import { deck, edits } from "./editing-deck.ts";
import reference from "./fixtures/editing-layout-desktop.json" with { type: "json" };

// 自動折り返しを改行文字として焼き付けず、PPTXを再び開いても本文と個々のセルを編集できる。
function paragraph(body: TextBody) {
  expect(body.wrap).toBe(true);
  expect(body.paragraphs).toHaveLength(1);
  return body.paragraphs[0]!.inlines.map((inline) => {
    assert(inline.type === "text", "自動折り返しを改行に変換しない");
    return inline.text;
  }).join("");
}

it("編集前後のPPTXにテキストボックスと表セルを保ち、折り返しは自動のままにする", () => {
  const editor = new Editor(deck);
  for (const state of ["before", "after"] as const) {
    if (state === "after") expect(editor.transact({ operations: edits }).ok).toBe(true);
    const { data, diagnostics } = exportPptx(editor.deck, { fonts: { targets: ["windows"] } });
    expect(diagnostics).toEqual([]);
    const imported = importPptx(data).deck;
    expect(imported.slides).toHaveLength(1);
    const boxes: Record<string, string> = {};
    for (const element of imported.slides[0]!.elements) {
      if (element.type === "shape" && element.textBox && element.text) boxes[element.name] = paragraph(element.text);
      if (element.type === "table") {
        expect(element.rows).toHaveLength(2);
        expect(element.columns).toHaveLength(2);
        for (const cell of element.cells) boxes[`${element.name}.r${cell.row}c${cell.column}`] = paragraph(cell.text);
      }
    }
    expect(boxes).toEqual(Object.fromEntries(Object.entries(reference[state].lines).map(([id, lines]) => [id, lines.join("")])));
  }
});
