import { createEmptyDeck, createSlide, Editor } from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

function setup() {
  const deck = createEmptyDeck();
  deck.slides.push({ ...createSlide("source"), notes: "元のノート" }, createSlide("blank"));
  const editor = new Editor(deck);
  const tools = createDeckTools(editor);
  const propose = (edits: unknown[]) => tools.execute("propose_edits", { baseVersion: editor.version, label: "局所編集", edits });
  const apply = (...edits: unknown[]) => {
    const result = propose(edits);
    expect(result.isError, result.content).toBe(false);
    expect(tools.accept(toolValue(result).proposalId).ok).toBe(true);
  };
  return { editor, tools, propose, apply };
}

it("表の末尾にセルIDを指定せず、行の追加と数値の入力を同時にできる", () => {
  const { editor, apply, propose } = setup();
  apply({
    type: "addTable",
    slideId: "source",
    id: "table",
    rect: { x: 20, y: 20, width: 240, height: 90 },
    preset: "banded",
    fontSize: 16,
    values: [
      ["項目", "数"],
      ["既存", 50],
    ],
  });
  const before = editor.deck;
  const original = before.slides[0]!.elements[0]!;
  if (original.type !== "table") throw new Error("Table not found.");
  expect(propose([{ type: "insertTableRow", elementId: "table", values: ["項目", 12, 20] }]).isError).toBe(true);
  expect(editor.deck).toBe(before);
  apply({ type: "insertTableRow", elementId: "table", height: 28, values: ["資料", 0] });
  const table = editor.deck.slides[0]!.elements[0]!;
  if (table.type !== "table") throw new Error("Table not found.");
  expect(table.rows).toHaveLength(3);
  expect(table.rows[2]!.height).toBe(28 * 12700);
  for (const [column, text] of ["資料", "0"].entries()) {
    const source = original.cells.find((cell) => cell.row === 1 && cell.column === column)!;
    const added = table.cells.find((cell) => cell.row === 2 && cell.column === column)!;
    expect(added).toMatchObject({
      fill: source.fill,
      borders: source.borders,
      text: { paragraphs: [{ inlines: [{ text, style: source.text.paragraphs[0]!.inlines[0]!.style }] }] },
    });
  }
  expect(table.cells.filter((c) => c.row !== 2)).toEqual(original.cells);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck.slides[0]!.elements[0]).toEqual(table);
});

it("指定セルの一致した数字だけを置換し、段落・書式・隣の値を保つ", () => {
  const { editor, propose, apply } = setup();
  apply({
    type: "addTable",
    slideId: "source",
    id: "table",
    rect: { x: 20, y: 20, width: 240, height: 90 },
    values: [["~32%\n対象者", "~32%"]],
    fontSize: 23,
  });
  const before = editor.deck.slides[0]!.elements[0]!;
  if (before.type !== "table") throw new Error("Table not found.");
  const edit = { type: "replaceAllText", slideId: "source", elementId: "table", cellId: "table.r0c0", query: "~32%", replacement: "~35%" };
  expect(propose([{ ...edit, query: "~99%" }]).isError).toBe(true);
  apply(edit);
  const after = editor.deck.slides[0]!.elements[0]!;
  if (after.type !== "table") throw new Error("Table not found.");
  const expected = structuredClone(before.cells[0]!);
  const run = expected.text.paragraphs[0]!.inlines[0]!;
  if (run.type !== "text") throw new Error("テキストがありません");
  run.text = "~35%";
  expect(after.cells).toEqual([expected, before.cells[1]]);
});

it("元のタイトル要素IDを使って、名前を変えた複製だけを作る", () => {
  const { editor, apply, propose } = setup();
  apply({
    type: "addContent",
    slideId: "source",
    content: { type: "text", id: "heading", text: "元の見出し", width: 200, height: 32, bold: true },
  });
  const before = editor.deck.slides[0]!;
  expect(propose([{ type: "duplicateSlide", slideId: "blank", title: { elementId: "heading", text: "新版" } }]).isError).toBe(true);
  apply({ type: "duplicateSlide", slideId: "source", id: "copy", title: { elementId: "heading", text: "新版" } });
  expect(editor.deck.slides.map(({ id }) => id)).toEqual(["source", "copy", "blank"]);
  expect(editor.deck.slides[0]).toEqual(before);
  expect(editor.deck.slides[1]).toMatchObject({
    notes: "元のノート",
    elements: [{ text: { paragraphs: [{ inlines: [{ text: "新版", style: { bold: true } }] }] } }],
  });
});

it("既存の白紙に構造付きで配置してノートを保持し、要素の入ったページへの上書きは拒否する", () => {
  const { editor, apply, propose } = setup();
  const layout = {
    type: "absolute",
    x: 0,
    y: 0,
    children: [{ type: "text", id: "card", text: "指標", x: 90, y: 90, width: 110, height: 45 }],
  };
  const edit = { type: "composeSlide", slideId: "source", layout };
  expect(propose([{ ...edit, id: "new" }]).isError).toBe(true);
  apply(edit);
  expect(editor.deck.slides.map(({ id }) => id)).toEqual(["source", "blank"]);
  expect(editor.deck.slides[0]).toMatchObject({ notes: "元のノート", layout: { type: "absolute" }, elements: [{ id: "card" }] });
  expect(propose([{ ...edit, layout: { ...layout, children: [{ ...layout.children[0], id: "card2" }] } }]).isError).toBe(true);
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck.slides[0]).toMatchObject({ notes: "元のノート", elements: [] });
});

it("同じ図形内の段落に異なる文字サイズを設定できる", () => {
  const { editor, apply, propose } = setup();
  const content = {
    type: "shape",
    id: "badge",
    geometry: "rect",
    width: 200,
    height: 100,
    fontSize: 16,
    fill: "accent1",
    paragraphs: [{ text: "参加人数" }, { text: "50人", fontSize: 36, bold: true }],
  };
  expect(propose([{ type: "addContent", slideId: "blank", content: { ...content, text: "重複" } }]).isError).toBe(true);
  apply({ type: "addContent", slideId: "blank", content });
  expect(editor.deck.slides[1]!.elements[0]).toMatchObject({
    text: {
      paragraphs: [
        { inlines: [{ text: "参加人数", style: { size: 1600, bold: false } }] },
        { inlines: [{ text: "50人", style: { size: 3600, bold: true } }] },
      ],
    },
  });
});
