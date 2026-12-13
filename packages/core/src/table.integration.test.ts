import { describe, expect, it } from "vitest";
import {
  applyTablePreset,
  changeTableAxis,
  clearTableCells,
  createDeck,
  createEmptyDeck,
  createFrame,
  createParagraph,
  createSlide,
  createTable,
  createTextRun,
  distributeTableAxis,
  duplicateElements,
  Editor,
  fitTableRows,
  getTextBody,
  mergeTableCells,
  migrateDeck,
  type Operation,
  parseTableTsv,
  pasteTableTsv,
  resizeTable,
  resizeTableAxis,
  resizeTableAxisById,
  SCHEMA_VERSION,
  setPlainText,
  setTableCellProps,
  splitTableCell,
  type TableElement,
  tableCellAt,
  tableCellFrame,
  tableToTsv,
  validateDeck,
} from "./index.ts";

function setup(rows = 3, columns = 3) {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 3000001, 1500001), rows, columns)]));
  const editor = new Editor(deck);
  const table = () => editor.deck.slides[0]!.elements[0] as TableElement;
  const apply = (operations: Operation[]) => expect(editor.transact({ operations }).ok).toBe(true);
  return { editor, table, apply };
}
const plain = (table: TableElement, row: number, col: number) =>
  tableCellAt(table, row, col)!
    .text.paragraphs.map((p) => p.inlines.map((i) => (i.type === "text" ? i.text : "\n")).join(""))
    .join("\n");

describe("表のモデルと操作", () => {
  it("keeps a stored cell order when a row or column is resized, so undo restores the table", () => {
    const { editor, table } = setup(2, 2);
    const reversed: TableElement = { ...table(), cells: table().cells.toReversed() };
    const deck = { ...editor.deck, slides: [{ ...editor.deck.slides[0]!, elements: [reversed] }] };
    expect(validateDeck(deck)).toEqual([]);
    const resized = new Editor(deck);
    for (const operations of [
      resizeTableAxis(resized.deck, "t", "row", 1, 600000),
      resizeTableAxis(resized.deck, "t", "column", 0, 600000),
    ]) {
      // A resize leaves the cell array alone, so it cannot conflict with a cell edit on rebase.
      expect(operations.flatMap((op) => (op.type === "setElementProps" ? Object.keys(op.props) : []))).not.toContain("cells");
      expect(resized.transact({ operations }).ok).toBe(true);
      expect((resized.deck.slides[0]!.elements[0] as TableElement).cells).toEqual(reversed.cells);
      expect(resized.undo()?.ok).toBe(true);
      expect(resized.deck).toEqual(deck);
    }
  });
  it("最小行高0を保存し、セルの必要高で拡張してUndoできる", () => {
    const { editor, table, apply } = setup(2, 2);
    apply(resizeTableAxis(editor.deck, "t", "row", 0, 0));
    apply(resizeTableAxis(editor.deck, "t", "row", 1, 0));
    expect(table().rows.map((r) => r.height)).toEqual([0, 0]);
    expect(validateDeck(editor.deck)).toEqual([]);
    expect(distributeTableAxis(editor.deck, "t", "row")).toEqual([]);
    const before = editor.deck;
    apply(fitTableRows(editor.deck, "t", Object.fromEntries(table().cells.map((c) => [c.id, 100000]))));
    expect(table().rows.map((r) => r.height)).toEqual([100000, 100000]);
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    apply(changeTableAxis(editor.deck, "t", "row", 1, "insert"));
    expect(table().rows.map((r) => r.height)).toEqual([0, 0, 0]);
    apply(resizeTable(editor.deck, "t", { x: 0, y: 0, cx: 1000000, cy: 900000 }));
    expect(table().rows.map((r) => r.height)).toEqual([300000, 300000, 300000]);
    expect(validateDeck(editor.deck)).toEqual([]);
  });
  it("新規表は本文が透明、先頭行だけ薄いグレーと太字で入力を始められる", () => {
    const { editor, table, apply } = setup();
    const initial = editor.deck;
    for (const cell of table().cells) {
      expect(cell.fill).toEqual(cell.row === 0 ? { kind: "solid", color: { kind: "rgb", value: "E8E8E8" } } : { kind: "none" });
      expect(cell.text.paragraphs[0]!.endStyle).toMatchObject({ size: 1800, bold: cell.row === 0 });
      apply(setPlainText(editor.deck, "t", "入力", cell.id));
      expect(table().cells.find((c) => c.id === cell.id)!.text.paragraphs[0]!.inlines[0]!.style.bold).toBe(cell.row === 0);
    }
    const filled = editor.deck;
    for (let i = 0; i < 9; i++) editor.undo();
    expect(editor.deck).toEqual(initial);
    for (let i = 0; i < 9; i++) editor.redo();
    expect(editor.deck).toEqual(filled);
  });
  it("整数の端数を保って分割し、結合領域の座標を計算する", () => {
    const { editor, table, apply } = setup();
    expect(validateDeck(editor.deck)).toEqual([]);
    expect(
      table()
        .columns.map((c) => c.width)
        .reduce((a, b) => a + b, 0),
    ).toBe(3000001);
    apply(mergeTableCells(editor.deck, "t", { row: 1, column: 1, rowSpan: 2, columnSpan: 2 }));
    const cell = tableCellAt(table(), 2, 2)!;
    expect(cell).toBe(tableCellAt(table(), 1, 1));
    expect(tableCellFrame(table(), cell)).toEqual({ x: 1000000, y: 500000, cx: 2000001, cy: 1000001 });
  });
  it("結合は全文字・書式を残し、解除は左上に文字を保持し、Undoは元のセルを復元する", () => {
    const { editor, table, apply } = setup();
    apply(setPlainText(editor.deck, "t", "甲", tableCellAt(table(), 0, 0)!.id));
    apply(setPlainText(editor.deck, "t", "乙", tableCellAt(table(), 1, 1)!.id));
    apply([{ type: "formatText", elementId: "t", cellId: tableCellAt(table(), 1, 1)!.id, from: 0, to: 1, style: { bold: true } }]);
    const before = editor.deck;
    apply(mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }));
    expect(plain(table(), 0, 0)).toBe("甲\n乙");
    expect(tableCellAt(table(), 0, 0)!.text.paragraphs[1]!.inlines[0]!.style.bold).toBe(true);
    expect(table().cells).toHaveLength(6);
    expect(() => mergeTableCells(editor.deck, "t", { row: 1, column: 1, rowSpan: 2, columnSpan: 2 })).toThrow("part of");
    apply(splitTableCell(editor.deck, "t", tableCellAt(table(), 0, 0)!.id));
    expect(table().cells).toHaveLength(9);
    expect(plain(table(), 0, 0)).toBe("甲\n乙");
    expect(plain(table(), 1, 1)).toBe("");
    editor.undo();
    editor.undo();
    expect(editor.deck).toEqual(before);
  });
  it.each(["row", "column"] as const)("%s の追加・削除は結合を拡縮し、左上を削除しても内容を保持する", (axis) => {
    const { editor, table, apply } = setup();
    const id = tableCellAt(table(), 0, 0)!.id;
    apply(setPlainText(editor.deck, "t", "残る文字", id));
    apply(mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }));
    apply(changeTableAxis(editor.deck, "t", axis, 1, "insert", 100000));
    const span = axis === "row" ? "rowSpan" : "columnSpan";
    expect(tableCellAt(table(), 0, 0)![span]).toBe(3);
    apply(changeTableAxis(editor.deck, "t", axis, 0, "delete"));
    expect(tableCellAt(table(), 0, 0)![span]).toBe(2);
    expect(plain(table(), 0, 0)).toBe("残る文字");
    apply(resizeTableAxis(editor.deck, "t", axis, 0, 234567));
    expect(validateDeck(editor.deck)).toEqual([]);
    apply(changeTableAxis(editor.deck, "t", axis, 0, "insert"));
    expect(plain(table(), axis === "row" ? 1 : 0, axis === "column" ? 1 : 0)).toBe("残る文字");
    expect(plain(table(), 0, 0)).toBe("");
  });
  it("新しい列は同じ行の近いセルから書式だけを引き継ぎ、列の追加をUndo/Redoできる", () => {
    const { editor, table, apply } = setup(3, 2);
    apply(applyTablePreset(editor.deck, "t", "banded"));
    apply(mergeTableCells(editor.deck, "t", { row: 1, column: 1, rowSpan: 2, columnSpan: 1 }));
    const header = tableCellAt(table(), 0, 1)!;
    apply(setPlainText(editor.deck, "t", "既存の見出し", header.id));
    apply([
      {
        type: "formatText",
        elementId: "t",
        cellId: header.id,
        from: 0,
        to: 3,
        style: { size: 2400, link: { url: "https://example.invalid" } },
      },
    ]);
    const before = editor.deck;
    const source = table();
    apply(changeTableAxis(editor.deck, "t", "column", 2, "insert"));
    for (const [row, col] of [1, 1, 0].entries()) {
      const original = tableCellAt(source, row, col)!;
      const inserted = tableCellAt(table(), row, 2)!;
      expect(inserted).toMatchObject({ rowSpan: 1, columnSpan: 1, fill: original.fill, borders: original.borders });
      expect(plain(table(), row, 2)).toBe("");
      expect(inserted.metadata).toBeUndefined();
    }
    const style = tableCellAt(table(), 0, 2)!.text.paragraphs[0]!.endStyle;
    expect(style).toMatchObject({ size: 2400, bold: true, color: { kind: "theme", value: "lt1" } });
    expect(style).not.toHaveProperty("link");
    expect(tableCellAt(table(), 2, 1)).toEqual(tableCellAt(source, 2, 1));
    const after = editor.deck;
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(before);
    expect(editor.redo()?.ok).toBe(true);
    expect(editor.deck).toEqual(after);
  });
  it("不完全な格子・重複・枠の寸法・回転・最後の行列の削除を拒否する", () => {
    const { editor, table } = setup(1, 1);
    for (const props of [
      { cells: [] },
      { cells: [...table().cells, { ...table().cells[0]!, id: "other" }] },
      { frame: { ...table().frame, cx: 3 } },
      { frame: { ...table().frame, rot: 60000 } },
    ]) {
      expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "t", props }] }).ok).toBe(false);
    }
    for (const axis of ["row", "column"] as const) expect(() => changeTableAxis(editor.deck, "t", axis, 0, "delete")).toThrow();
    expect(() => getTextBody(editor.deck, "t")).toThrow();
    expect(() => getTextBody(editor.deck, "t", "missing")).toThrow();
    expect(validateDeck(editor.deck)).toEqual([]);
  });
  it("セル書式・段落・本文設定をUndoし、同じ表への古い提案を競合にする", () => {
    const { editor, table, apply } = setup();
    const cell = table().cells[0]!;
    const before = editor.deck;
    const operations = [...setPlainText(editor.deck, "t", "提案", cell.id)];
    apply(setTableCellProps(editor.deck, "t", cell.id, { fill: { kind: "none" } }));
    apply([
      { type: "setParagraphProps", elementId: "t", cellId: cell.id, index: 0, props: { align: "center" } },
      { type: "setTextBodyProps", elementId: "t", cellId: cell.id, props: { anchor: "bottom" } },
    ]);
    const proposal = editor.propose({ baseVersion: 0, operations });
    expect(proposal.conflicts.length).toBeGreaterThan(0);
    editor.undo();
    editor.undo();
    expect(editor.deck).toEqual(before);
  });
  it("merges text edits in different cells, rebases ranges in the same cell and judges a replaced cell list by value", () => {
    const { editor, table, apply } = setup();
    const [a, b] = table().cells as [TableElement["cells"][number], TableElement["cells"][number]];
    apply([...setPlainText(editor.deck, "t", "あいう", a.id), ...setPlainText(editor.deck, "t", "かき", b.id)]);
    const base = editor.version;
    // A person typed at the start of cell a, and the row grew to fit.
    apply([{ type: "replaceText", elementId: "t", cellId: a.id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("前")])] }]);
    apply(resizeTableAxis(editor.deck, "t", "row", 0, table().rows.map((r) => r.height)[0]! + 1000));
    // Resizing a row does not rewrite the cell list.
    expect(resizeTableAxis(editor.deck, "t", "row", 0, table().rows.map((r) => r.height)[0]! + 1)[0]).not.toHaveProperty("props.cells");
    const proposal = editor.propose({
      baseVersion: base,
      operations: [
        ...setPlainText(editor.deck, "t", "くけこ", b.id),
        { type: "replaceText", elementId: "t", cellId: a.id, from: 3, to: 3, paragraphs: [createParagraph([createTextRun("後")])] },
      ],
    });
    expect(proposal.conflicts).toEqual([]);
    expect(editor.accept(proposal).ok).toBe(true);
    expect(plain(table(), 0, 0)).toBe("前あいう後");
    expect(plain(table(), 0, 1)).toBe("くけこ");

    // A person who sets the fill of cell b through the cell list changes only that cell.
    const versionBeforeFill = editor.version;
    apply(setTableCellProps(editor.deck, "t", b.id, { fill: { kind: "none" } }));
    const typing = editor.propose({
      baseVersion: versionBeforeFill,
      operations: [
        { type: "replaceText", elementId: "t", cellId: a.id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("x")])] },
      ],
    });
    expect(editor.accept(typing).ok).toBe(true);
    expect(plain(table(), 0, 0)).toBe("x前あいう後");
    expect(table().cells.find((cell) => cell.id === b.id)!.fill).toEqual({ kind: "none" });

    // A stale proposal that replaces the cell list would overwrite the text a person typed since.
    const versionBeforeTyping = editor.version;
    const fill = setTableCellProps(editor.deck, "t", b.id, { fill: { kind: "solid", color: { kind: "theme", value: "accent1" } } });
    apply([{ type: "replaceText", elementId: "t", cellId: a.id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("y")])] }]);
    expect(editor.propose({ baseVersion: versionBeforeTyping, operations: fill }).conflicts.map((c) => c.code)).toEqual([
      "concurrent-edit",
    ]);
    const remove = editor.propose({ baseVersion: versionBeforeTyping, operations: [{ type: "deleteElement", elementId: "t" }] });
    expect(remove.conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
  });
  it("v1を変更せずv2へ移行し、未知の版と偽のv1表を拒否する", () => {
    const legacy = { ...createEmptyDeck(), schemaVersion: 1 };
    expect(migrateDeck(legacy)).toEqual(createEmptyDeck());
    expect(legacy.schemaVersion).toBe(1);
    expect(() => migrateDeck({ ...legacy, schemaVersion: 999 })).toThrow();
    expect(() => migrateDeck({ ...setup().editor.deck, schemaVersion: 1 })).toThrow("Version 1");
  });
});

describe("表の内容に合わせた寸法", () => {
  it("結合セルの高さを満たし、縮小は明示したときだけ行い、Undoで寸法を復元する", async () => {
    const { fitTableRows, distributeTableAxis } = await import("./table.ts");
    const { editor, table, apply } = setup();
    apply(mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 1 }));
    const before = editor.deck;
    const heights = Object.fromEntries(table().cells.map((c) => [c.id, c.rowSpan === 2 ? 2000003 : 250000]));
    apply(fitTableRows(editor.deck, "t", heights));
    expect(table().rows.map((r) => r.height)[0]! + table().rows.map((r) => r.height)[1]!).toBe(2000003);
    expect(fitTableRows(editor.deck, "t", heights)).toEqual([]);
    editor.undo();
    expect(editor.deck).toEqual(before);
    apply(fitTableRows(editor.deck, "t", heights, "fit"));
    expect(table().rows.map((r) => r.height)[2]).toBe(250000);
    const total = table().frame.cy;
    apply(distributeTableAxis(editor.deck, "t", "row"));
    expect(Math.max(...table().rows.map((r) => r.height)) - Math.min(...table().rows.map((r) => r.height))).toBeLessThanOrEqual(1);
    expect(table().frame.cy).toBe(total);
    expect(() => fitTableRows(editor.deck, "t", {})).toThrow();
  });
});

it("表全体のリサイズは結合・本文を保ち、整数の行列寸法を枠に一致させる", () => {
  const { editor, table, apply } = setup();
  apply(mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 2 }));
  apply(resizeTableAxis(editor.deck, "t", "column", 0, 2000000));
  const before = editor.deck,
    cells = table().cells;
  const originalWidths = table().columns.map((c) => c.width);
  const bounds = { x: -1000000, y: 100000, cx: 5000003, cy: 2600003 };
  apply(resizeTable(editor.deck, "t", bounds));
  expect(table().frame).toMatchObject(bounds);
  expect(table().cells).toEqual(cells);
  expect(
    table()
      .columns.map((c) => c.width)
      .reduce((a, b) => a + b, 0),
  ).toBe(bounds.cx);
  expect(
    table()
      .rows.map((r) => r.height)
      .reduce((a, b) => a + b, 0),
  ).toBe(bounds.cy);
  expect(table().columns.map((c) => c.width)[0]! / table().columns.map((c) => c.width)[1]!).toBeCloseTo(
    originalWidths[0]! / originalWidths[1]!,
    4,
  );
  const after = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(before);
  editor.redo();
  expect(editor.deck).toEqual(after);
  apply(resizeTable(editor.deck, "t", { x: 0, y: 0, cx: 3, cy: 3 }));
  expect(table().columns.map((c) => c.width)).toEqual([1, 1, 1]);
  apply(resizeTable(editor.deck, "t", bounds));
  expect(validateDeck(editor.deck)).toEqual([]);
  expect(() => resizeTable(editor.deck, "t", { ...bounds, cx: 0 })).toThrow();
});

function sample() {
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 3000000, 2000000), 2, 3)]));
  return deck;
}
const table = (editor: Editor) => editor.deck.slides[0]!.elements[0] as TableElement;

describe("行・列の安定ID", () => {
  it("挿入後も保留したサイズ変更は同じ行に載り、提案だけをUndoできる", () => {
    const editor = new Editor(sample());
    const target = table(editor).rows[1]!.id;
    const proposal = editor.propose({ baseVersion: 0, operations: resizeTableAxisById(editor.deck, "t", "row", target, 900000) });
    expect(editor.transact({ operations: changeTableAxis(editor.deck, "t", "row", 0, "insert") }).ok).toBe(true);
    const inserted = editor.deck;
    expect(editor.accept(proposal).ok).toBe(true);
    expect(table(editor).rows[2]).toEqual({ id: target, height: 900000 });
    expect(editor.undo()?.ok).toBe(true);
    expect(editor.deck).toEqual(inserted);
  });
  it("異なる行のサイズ変更は両立し、同じ行の変更と削除は競合する", () => {
    for (const same of [false, true]) {
      const editor = new Editor(sample());
      const [a, b] = table(editor).rows;
      const p = editor.propose({ baseVersion: 0, operations: resizeTableAxisById(editor.deck, "t", "row", a!.id, 700000) });
      editor.transact({ operations: resizeTableAxisById(editor.deck, "t", "row", (same ? a : b)!.id, 800000) });
      const before = editor.deck;
      expect(editor.accept(p).ok).toBe(!same);
      if (same) expect(editor.deck).toBe(before);
    }
    const editor = new Editor(sample());
    const p = editor.propose({
      baseVersion: 0,
      operations: resizeTableAxisById(editor.deck, "t", "row", table(editor).rows[0]!.id, 700000),
    });
    editor.transact({ operations: changeTableAxis(editor.deck, "t", "row", 0, "delete") });
    expect(editor.accept(p).ok).toBe(false);
  });
  it("複製のIDは行列・セルも新しくし、全Undo/RedoでIDを復元する", () => {
    const editor = new Editor(sample());
    const initial = editor.deck;
    editor.transact({ operations: duplicateElements(editor.deck, ["t"]) });
    const copy = editor.deck.slides[0]!.elements[1] as TableElement;
    expect(copy.rows[0]!.id).not.toBe(table(editor).rows[0]!.id);
    expect(copy.columns[0]!.id).not.toBe(table(editor).columns[0]!.id);
    const final = editor.deck;
    editor.undo();
    expect(editor.deck).toEqual(initial);
    editor.redo();
    expect(editor.deck).toEqual(final);
  });
  it("v2表を決定的に移行し、既存IDとの衝突を回避して入力を維持する", () => {
    const deck = sample();
    const t = deck.slides[0]!.elements[0] as TableElement;
    const { rows, columns, ...base } = t;
    const old = {
      ...deck,
      schemaVersion: 2,
      slides: [
        { ...deck.slides[0], elements: [{ ...base, rowHeights: rows.map((r) => r.height), columnWidths: columns.map((c) => c.width) }] },
      ],
    };
    const before = JSON.stringify(old);
    const migrated = migrateDeck(old);
    expect(migrateDeck(old)).toEqual(migrated);
    expect(migrateDeck(migrated)).toEqual(migrated);
    expect(migrated.schemaVersion).toBe(SCHEMA_VERSION);
    expect(JSON.stringify(old)).toBe(before);
    expect((migrated.slides[0]!.elements[0] as TableElement).rows).toEqual(rows);
  });
});

it("別の表への挿入を挟んでも提案した行とセルのIDを維持する", () => {
  const deck = sample();
  deck.slides[0]!.elements.push(createTable("other", createFrame(0, 0, 3000000, 2000000), 2, 3));
  const editor = new Editor(deck);
  const operations = changeTableAxis(editor.deck, "t", "row", 1, "insert");
  const draft = new Editor(editor.deck);
  expect(draft.transact({ operations }).ok).toBe(true);
  const newCell = table(draft).cells.find((c) => c.row === 1)!;
  operations.push(...setPlainText(draft.deck, "t", "追加セルへの変更", newCell.id));
  const proposal = editor.propose({ baseVersion: 0, operations });
  const expected = proposal.preview!.slides[0]!.elements[0];
  expect(editor.transact({ operations: changeTableAxis(editor.deck, "other", "row", 1, "insert") }).ok).toBe(true);
  expect(editor.accept(proposal).ok).toBe(true);
  expect(table(editor)).toEqual(expected);
});

it("追加セルIDの過不足・重複・既存IDとの衝突を原子的に拒否する", () => {
  const editor = new Editor(sample());
  const op = changeTableAxis(editor.deck, "t", "row", 1, "insert")[0]!;
  if (op.type !== "insertTableAxis") throw new Error("操作の種類が異なります");
  const before = editor.deck;
  for (const cellIds of [op.cellIds.slice(1), [...op.cellIds, "extra"], op.cellIds.map(() => "same"), ["t", ...op.cellIds.slice(1)]]) {
    expect(editor.transact({ operations: [{ ...op, cellIds }] }).ok).toBe(false);
    expect(editor.deck).toBe(before);
    expect(editor.version).toBe(0);
    expect(editor.canUndo).toBe(false);
  }
});

const clipboardSetup = () => {
  const deck = createEmptyDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 3000000, 1500000), 2, 2)]));
  const editor = new Editor(deck);
  return { editor, table: () => editor.deck.slides[0]!.elements[0] as TableElement };
};
it("改行・タブ・引用符・空欄を往復し、足りない行列の追加も一度にUndoする", () => {
  const { editor, table } = clipboardSetup();
  const initial = editor.deck;
  const value = '"改行\nあり"\t"引用""符"\t"タブ\tあり"\r\n\t末尾\t';
  expect(editor.transact({ operations: pasteTableTsv(editor.deck, "t", 0, 0, value) }).ok).toBe(true);
  expect(table().columns.map((c) => c.width)).toHaveLength(3);
  expect(parseTableTsv(tableToTsv(table(), { row: 0, column: 0, rowSpan: 2, columnSpan: 3 }))).toEqual(parseTableTsv(value));
  const pasted = editor.deck;
  editor.undo();
  expect(editor.deck).toEqual(initial);
  editor.redo();
  expect(editor.deck).toEqual(pasted);
  expect(editor.transact({ operations: clearTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 3 }) }).ok).toBe(
    true,
  );
  expect(table().cells.every((c) => c.text.paragraphs[0]!.inlines.length === 0)).toBe(true);
  editor.undo();
  expect(editor.deck).toEqual(pasted);
});
it("結合先に複数値が入る貼り付けと部分交差を拒否し、単一値は結合セルに入る", () => {
  const { editor, table } = clipboardSetup();
  editor.transact({ operations: mergeTableCells(editor.deck, "t", { row: 0, column: 0, rowSpan: 2, columnSpan: 1 }) });
  const before = editor.deck;
  expect(() => pasteTableTsv(editor.deck, "t", 0, 0, "A\tB\nC\tD")).toThrow("Multiple values");
  expect(() => pasteTableTsv(editor.deck, "t", 1, 0, "A\tB")).toThrow("entire merged cell");
  expect(editor.deck).toBe(before);
  expect(editor.transact({ operations: pasteTableTsv(editor.deck, "t", 1, 0, "単一") }).ok).toBe(true);
  expect(getTextBody(editor.deck, "t", table().cells[0]!.id).paragraphs[0]!.inlines[0]).toMatchObject({ text: "単一" });
});
it("TSVの末尾改行・不揃いな列・不正な引用符を扱う", () => {
  expect(parseTableTsv("a\tb\r\nc\r\n")).toEqual([
    ["a", "b"],
    ["c", ""],
  ]);
  expect(() => parseTableTsv('"未完')).toThrow();
  expect(() => parseTableTsv('"a"b')).toThrow();
  expect(() => parseTableTsv(Array(101).fill("x").join("\t"))).toThrow();
});
