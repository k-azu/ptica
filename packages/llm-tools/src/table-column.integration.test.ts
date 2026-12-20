import { applyTablePreset } from "@ptica/core/engine";
import {
  createEmptyDeck,
  createFrame,
  createSlide,
  createTable,
  Editor,
  mergeTableCells,
  resizeTableAxis,
  type TableElement,
  tableCellAt,
} from "@ptica/extension-office/model";
import { expect, it } from "vitest";
import { toolError, toolValue } from "../../../tests/fixtures/tool-results.ts";
import { createDeckTools } from "./index.ts";

const PT = 12700;
function setup() {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 240 * PT, 150 * PT), 3, 2)]));
  const editor = new Editor(deck);
  expect(editor.transact({ operations: applyTablePreset(editor.deck, "t", "banded") }).ok).toBe(true);
  const tools = createDeckTools(editor);
  const table = () => editor.deck.slides[0]!.elements[0] as TableElement;
  const propose = (fields: Record<string, unknown>) =>
    tools.execute("propose_edits", {
      baseVersion: editor.version,
      label: "列の追加",
      edits: [{ type: "insertTableColumn", elementId: "t", ...fields }],
    });
  const accept = (result: ReturnType<typeof propose>) => {
    expect(result.isError, result.content).toBe(false);
    expect(tools.accept(toolValue(result).proposalId).ok).toBe(true);
  };
  return { editor, table, tools, propose, accept };
}

it("列幅・位置・値を指定し、表全体の幅と書式を保った提案を一度で作る", () => {
  const { editor, table, propose, accept } = setup();
  const before = editor.deck;
  const original = table();
  const result = propose({ index: 1, width: 80, values: ["備考", 42, "1行目\n2行目"] });
  expect(editor.deck).toBe(before);
  accept(result);
  expect(table().frame).toEqual(original.frame);
  expect(table().rows).toEqual(original.rows);
  expect(table().columns.map(({ width }) => width)).toEqual([80 * PT, 80 * PT, 80 * PT]);
  for (const [row, text] of [["備考"], ["42"], ["1行目", "2行目"]].entries()) {
    const source = tableCellAt(original, row, 0)!;
    const added = tableCellAt(table(), row, 1)!;
    expect(added).toMatchObject({ fill: source.fill, borders: source.borders });
    expect(added.text.paragraphs).toMatchObject(
      text.map((value) => ({
        inlines: [{ text: value, style: source.text.paragraphs[0]!.endStyle }],
      })),
    );
    expect(tableCellAt(table(), row, 2)).toEqual({ ...tableCellAt(original, row, 1), column: 2 });
  }
  const after = editor.deck;
  expect(editor.undo()?.ok).toBe(true);
  expect(editor.deck).toEqual(before);
  expect(editor.redo()?.ok).toBe(true);
  expect(editor.deck).toEqual(after);
});

it("幅を広げる指定では既存列の幅を保持し、値のない行も空欄を作る", () => {
  const { table, propose, accept } = setup();
  accept(propose({ width: 40, preserveWidth: false, values: ["メモ", null] }));
  expect(table().columns.map(({ width }) => width)).toEqual([120 * PT, 120 * PT, 40 * PT]);
  expect(table().frame.cx).toBe(280 * PT);
  expect(tableCellAt(table(), 1, 2)!.text.paragraphs[0]!.inlines).toEqual([]);
  expect(tableCellAt(table(), 2, 2)!.text.paragraphs[0]!.inlines).toEqual([]);
});

it("異なる列幅を比例調整し、高さが0の行もそのまま保つ", () => {
  const { editor, table, propose, accept } = setup();
  expect(
    editor.transact({
      operations: [...resizeTableAxis(editor.deck, "t", "column", 0, 180 * PT), ...resizeTableAxis(editor.deck, "t", "row", 1, 0)],
    }).ok,
  ).toBe(true);
  const before = table();
  accept(propose({ index: 0, width: 100 }));
  expect(table().frame).toEqual(before.frame);
  expect(table().rows).toEqual(before.rows);
  expect(table().columns.map(({ width }) => width)).toEqual([100 * PT, 120 * PT, 80 * PT]);
});

it("維持できない幅、範囲外の値、結合済みセルへの上書きを提案の前に拒否する", () => {
  const { editor, tools, propose, accept, table } = setup();
  expect(editor.transact({ operations: mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 1, columnSpan: 2 }) }).ok).toBe(
    true,
  );
  const before = editor.deck;
  for (const [fields, expected] of [
    [{ width: 240 }, "preserve total width"],
    [{ values: [1, 2, 3, 4] }, "number of rows"],
    [{ index: 1, values: ["上書き"] }, "merged cell"],
  ] as const) {
    const result = propose(fields);
    expect(result.isError).toBe(true);
    expect(toolError(result).error).toContain(expected);
  }
  expect(editor.deck).toBe(before);
  expect(tools.pending()).toHaveLength(0);
  accept(propose({ index: 1, values: [null, "追加"] }));
  expect(tableCellAt(table(), 0, 0)!.columnSpan).toBe(3);
});
