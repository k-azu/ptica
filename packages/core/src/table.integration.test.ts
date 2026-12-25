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
} from "@ptica/core/engine";
import { describe, expect, it } from "vitest";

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
      apply(setPlainText(editor.deck, { elementId: "t", cellId: cell.id }, "入力"));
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
    apply(setPlainText(editor.deck, { elementId: "t", cellId: tableCellAt(table(), 0, 0)!.id }, "甲"));
    apply(setPlainText(editor.deck, { elementId: "t", cellId: tableCellAt(table(), 1, 1)!.id }, "乙"));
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
    apply(setPlainText(editor.deck, { elementId: "t", cellId: id }, "残る文字"));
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
  it.each(["row", "column"] as const)("inserts and deletes several of a %s at once, through a merged cell at the edge of them", (axis) => {
    const { editor, table, apply } = setup(4, 4);
    const span = axis === "row" ? "rowSpan" : "columnSpan";
    const at = (index: number) => tableCellAt(table(), ...((axis === "row" ? [index, 0] : [0, index]) as [number, number]))!;
    const count = () => (axis === "row" ? table().rows : table().columns).length;
    // The cell covers the second and the third of the four.
    apply(
      mergeTableCells(editor.deck, "t", {
        row: axis === "row" ? 1 : 0,
        column: axis === "row" ? 0 : 1,
        rowSpan: axis === "row" ? 2 : 1,
        columnSpan: axis === "row" ? 1 : 2,
      }),
    );
    apply(setPlainText(editor.deck, { elementId: "t", cellId: at(1).id }, "残る文字"));
    const before = editor.deck;
    // Inside the merged cell it grows, and before it the new ones stand alone.
    apply(changeTableAxis(editor.deck, "t", axis, 2, "insert", undefined, 3));
    expect([count(), at(1)[span], at(4).id]).toEqual([7, 5, at(1).id]);
    editor.undo();
    expect(editor.deck).toEqual(before);
    apply(changeTableAxis(editor.deck, "t", axis, 1, "insert", undefined, 2));
    expect([count(), at(1)[span], at(2)[span], at(3)[span]]).toEqual([6, 1, 1, 2]);
    expect(validateDeck(editor.deck)).toEqual([]);
    editor.undo();
    // The deleted ones reach into it: what is left keeps the text, and nothing is left when all of it goes.
    apply(changeTableAxis(editor.deck, "t", axis, 0, "delete", undefined, 2));
    expect([count(), at(0)[span]]).toEqual([2, 1]);
    expect(plain(table(), 0, 0)).toBe("残る文字");
    editor.undo();
    expect(editor.deck).toEqual(before);
    apply(changeTableAxis(editor.deck, "t", axis, 1, "delete", undefined, 2));
    expect([count(), JSON.stringify(table()).includes("残る文字")]).toEqual([2, false]);
    expect(validateDeck(editor.deck)).toEqual([]);
    for (const wrong of [0, 2, 1.5])
      expect(() => changeTableAxis(editor.deck, "t", axis, 0, "delete", undefined, wrong)).toThrow(
        expect.objectContaining({ code: "invalid-range" }),
      );
  });
  it("新しい列は同じ行の近いセルから書式だけを引き継ぎ、列の追加をUndo/Redoできる", () => {
    const { editor, table, apply } = setup(3, 2);
    apply(applyTablePreset(editor.deck, "t", "banded"));
    apply(mergeTableCells(editor.deck, "t", { row: 1, column: 1, rowSpan: 2, columnSpan: 1 }));
    const header = tableCellAt(table(), 0, 1)!;
    apply(setPlainText(editor.deck, { elementId: "t", cellId: header.id }, "既存の見出し"));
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
    for (const [props, code] of [
      [{ cells: [] }, "invalid-operation"],
      [{ cells: [...table().cells, { ...table().cells[0]!, id: "other" }] }, "invalid-table-grid"],
      [{ frame: { ...table().frame, cx: 3 } }, "invalid-table-size"],
      [{ frame: { ...table().frame, rot: 60000 } }, "invalid-table-transform"],
    ] satisfies [Extract<Operation, { type: "setElementProps" }>["props"], string][]) {
      expect(editor.transact({ operations: [{ type: "setElementProps", elementId: "t", props }] })).toMatchObject({
        ok: false,
        errors: [{ code }],
      });
    }
    for (const axis of ["row", "column"] as const)
      expect(() => changeTableAxis(editor.deck, "t", axis, 0, "delete")).toThrow(expect.objectContaining({ code: "invalid-range" }));
    expect(() => getTextBody(editor.deck, "t")).toThrow(expect.objectContaining({ code: "invalid-target" }));
    expect(() => getTextBody(editor.deck, "t", "missing")).toThrow(expect.objectContaining({ code: "invalid-target" }));
    expect(validateDeck(editor.deck)).toEqual([]);
  });
  it("セル書式・段落・本文設定をUndoし、同じ表への古い提案を競合にする", () => {
    const { editor, table, apply } = setup();
    const cell = table().cells[0]!;
    const before = editor.deck;
    const operations = [...setPlainText(editor.deck, { elementId: "t", cellId: cell.id }, "提案")];
    apply(setTableCellProps(editor.deck, "t", cell.id, { fill: { kind: "none" } }));
    apply([
      { type: "setParagraphProps", elementId: "t", cellId: cell.id, index: 0, props: { align: "center" } },
      { type: "setTextBodyProps", elementId: "t", cellId: cell.id, props: { anchor: "bottom" } },
    ]);
    const proposal = editor.propose({ baseVersion: 0, operations });
    expect(proposal.conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
    editor.undo();
    editor.undo();
    expect(editor.deck).toEqual(before);
  });
  it("conflicts on edits to different cells, since a table is one element, and merges edits to other targets", () => {
    const { editor, table, apply } = setup();
    const [a, b] = table().cells as [TableElement["cells"][number], TableElement["cells"][number]];
    apply([
      ...setPlainText(editor.deck, { elementId: "t", cellId: a.id }, "あいう"),
      ...setPlainText(editor.deck, { elementId: "t", cellId: b.id }, "かき"),
    ]);
    const base = editor.version;
    const operations: Operation[] = [
      ...setPlainText(editor.deck, { elementId: "t", cellId: b.id }, "くけこ"),
      { type: "replaceText", elementId: "t", cellId: a.id, from: 3, to: 3, paragraphs: [createParagraph([createTextRun("後")])] },
    ];
    // A person typed at the start of cell a.
    apply([{ type: "replaceText", elementId: "t", cellId: a.id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("前")])] }]);
    expect(editor.propose({ baseVersion: base, operations }).conflicts.map((c) => c.target)).toEqual(["element:t"]);

    // Another target, such as the notes of the slide, does not hold the table.
    const versionBeforeNotes = editor.version;
    const later: Operation[] = [
      ...setPlainText(editor.deck, { elementId: "t", cellId: b.id }, "くけこ"),
      { type: "replaceText", elementId: "t", cellId: a.id, from: 4, to: 4, paragraphs: [createParagraph([createTextRun("後")])] },
    ];
    apply([{ type: "setSlideProps", slideId: "s", props: { notes: "メモ" } }]);
    expect(editor.accept(editor.propose({ baseVersion: versionBeforeNotes, operations: later })).ok).toBe(true);
    expect(plain(table(), 0, 0)).toBe("前あいう後");
    expect(plain(table(), 0, 1)).toBe("くけこ");

    const versionBeforeTyping = editor.version;
    apply([{ type: "replaceText", elementId: "t", cellId: a.id, from: 0, to: 0, paragraphs: [createParagraph([createTextRun("y")])] }]);
    const remove = editor.propose({ baseVersion: versionBeforeTyping, operations: [{ type: "deleteElement", elementId: "t" }] });
    expect(remove.conflicts.map((c) => c.code)).toEqual(["concurrent-edit"]);
  });
  it("v1を変更せずv2へ移行し、未知の版と偽のv1表を拒否する", () => {
    const legacy = { ...createEmptyDeck(), schemaVersion: 1 };
    expect(migrateDeck(legacy)).toEqual(createEmptyDeck());
    expect(legacy.schemaVersion).toBe(1);
    expect(() => migrateDeck({ ...legacy, schemaVersion: 999 })).toThrow("Unsupported document schema version.");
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
    expect(() => fitTableRows(editor.deck, "t", {})).toThrow(expect.objectContaining({ code: "invalid-size" }));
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
  expect(() => resizeTable(editor.deck, "t", { ...bounds, cx: 0 })).toThrow(expect.objectContaining({ code: "invalid-size" }));
});

function sample() {
  const deck = createDeck();
  deck.slides.push(createSlide("s", [createTable("t", createFrame(0, 0, 3000000, 2000000), 2, 3)]));
  return deck;
}
const table = (editor: Editor) => editor.deck.slides[0]!.elements[0] as TableElement;

describe("行・列の安定ID", () => {
  it("conflicts on a pending row size after a person inserted, resized or deleted any row of the table", () => {
    const edits: ((editor: Editor) => Operation[])[] = [
      (editor) => changeTableAxis(editor.deck, "t", "row", 0, "insert"),
      (editor) => resizeTableAxisById(editor.deck, "t", "row", table(editor).rows[1]!.id, 800000),
      (editor) => resizeTableAxisById(editor.deck, "t", "row", table(editor).rows[0]!.id, 800000),
      (editor) => changeTableAxis(editor.deck, "t", "row", 0, "delete"),
    ];
    for (const edit of edits) {
      const editor = new Editor(sample());
      const p = editor.propose({
        baseVersion: 0,
        operations: resizeTableAxisById(editor.deck, "t", "row", table(editor).rows[0]!.id, 700000),
      });
      expect(editor.transact({ operations: edit(editor) }).ok).toBe(true);
      const before = editor.deck;
      expect(editor.accept(p)).toMatchObject({ ok: false, errors: [{ code: "concurrent-edit" }] });
      expect(editor.deck).toBe(before);
    }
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
  operations.push(...setPlainText(draft.deck, { elementId: "t", cellId: newCell.id }, "追加セルへの変更"));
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
  for (const [cellIds, codes] of [
    [op.cellIds.slice(1), ["invalid-cell-ids"]],
    [[...op.cellIds, "extra"], ["invalid-cell-ids"]],
    [op.cellIds.map(() => "same"), ["duplicate-id", "duplicate-id"]],
    [["t", ...op.cellIds.slice(1)], ["duplicate-id"]],
  ] satisfies [string[], string[]][]) {
    expect(editor.transact({ operations: [{ ...op, cellIds }] })).toMatchObject({ ok: false, errors: codes.map((code) => ({ code })) });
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
  expect(() => parseTableTsv('"未完')).toThrow(expect.objectContaining({ code: "invalid-tsv" }));
  expect(() => parseTableTsv('"a"b')).toThrow(expect.objectContaining({ code: "invalid-tsv" }));
  expect(() => parseTableTsv(Array(101).fill("x").join("\t"))).toThrow(expect.objectContaining({ code: "invalid-range" }));
});
